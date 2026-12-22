/**
 * Producer: Checker-verified metadata and hidden-data scrubber for `.docx` files.
 *
 * Runs 100% locally in the browser (zero network, zero AI). Produces a clean
 * copy plus a plain-English `ScrubDocxReport` listing everything found and
 * removed. The output should always be gated by the independent Checker
 * (`checkScrubbedDocx` in `src/checker/scrub-check.ts`).
 */
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { NS } from '../common/namespaces';
import { unzip, zip } from '../common/zip';
import { acceptChangesInElement, partHasTrackedChanges } from './accept-changes';

const W = NS.w;
const W_STRICT = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
const isWordNs = (ns: string | null | undefined): boolean => ns === W || ns === W_STRICT;

const COMMENT_PART_RE = /^word\/(?:comments|commentsExtended|commentsIds|commentsExtensible|people)(?:\d*)\.xml$/i;
const COMMENT_REL_SUFFIXES = new Set(['comments', 'commentsExtended', 'commentsIds', 'commentsExtensible', 'people']);
const CORE_CLEAR_FIELDS = new Set([
  'creator',
  'lastModifiedBy',
  'title',
  'subject',
  'description',
  'keywords',
  'category',
  'contentStatus',
  'lastPrinted',
  'revision',
  'created',
  'modified',
]);
const APP_CLEAR_FIELDS = new Set([
  'Company',
  'Manager',
  'Template',
  'TotalTime',
  'Application',
  'AppVersion',
  'HyperlinkBase',
  'DocSecurity',
  'HeadingPairs',
  'TitlesOfParts',
  'HLinks',
  'LinksUpToDate',
  'SharedDoc',
]);
const TRACKED_ELEMENT_NAMES = new Set([
  'ins',
  'del',
  'moveFrom',
  'moveTo',
  'cellIns',
  'cellDel',
  'cellMerge',
  'numberingChange',
  'rPrChange',
  'pPrChange',
  'sectPrChange',
  'tblPrChange',
  'tblPrExChange',
  'tcPrChange',
  'trPrChange',
  'tblGridChange',
]);

export interface ScrubDocxOptions {
  /** Remove hidden text runs (`w:vanish`). Defaults to `false` (report only). */
  removeHiddenText?: boolean;
}

export interface ScrubDocxReport {
  trackedChangesRemoved: number;
  trackRevisionsDisabled: boolean;
  commentsRemoved: number;
  commentPartsRemoved: number;
  propertiesCleared: number;
  customPropertiesRemoved: boolean;
  thumbnailRemoved: boolean;
  rsidsRemoved: number;
  customXmlStoresRemoved: number;
  customXmlStoresPreserved: number;
  hiddenTextRunsFound: number;
  hiddenTextRunsRemoved: number;
  /** Plain-English summary suitable for showing directly to the user. */
  summary: string;
}

export interface ScrubDocxResult {
  docx: Uint8Array;
  report: ScrubDocxReport;
}

type El = Element;

const isEl = (node: Node | null | undefined): node is El => !!node && node.nodeType === 1;
const isW = (node: Node | null | undefined, name?: string): node is El =>
  isEl(node) && isWordNs(node.namespaceURI) && (name === undefined || node.localName === name);

function childElements(el: El): El[] {
  const out: El[] = [];
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (isEl(n)) out.push(n);
  }
  return out;
}

function findChildW(el: El | undefined, name: string): El | undefined {
  if (!el) return undefined;
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (isW(n, name)) return n;
  }
  return undefined;
}

function wordAttr(el: El, localName: string): string | undefined {
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes.item(i);
    if (!a) continue;
    if (a.localName === localName && (isWordNs(a.namespaceURI) || a.namespaceURI === null || a.namespaceURI === '')) {
      return a.value;
    }
  }
  return undefined;
}

function relsPathFor(partName: string): string {
  const slash = partName.lastIndexOf('/');
  if (slash < 0) return `_rels/${partName}.rels`;
  return `${partName.slice(0, slash)}/_rels/${partName.slice(slash + 1)}.rels`;
}

function ownerPartForRels(relsPath: string): string {
  const lower = relsPath.toLowerCase();
  if (lower === '_rels/.rels') return '';
  return relsPath.replace(/_rels\/([^/]+)\.rels$/i, '$1');
}

function resolveTarget(sourcePart: string, target: string): string {
  let decoded = target;
  try {
    decoded = decodeURIComponent(target);
  } catch {
    decoded = target;
  }
  const cleaned = decoded.replace(/\\/g, '/');
  const baseParts = cleaned.startsWith('/') ? [] : sourcePart.split('/').slice(0, -1);
  for (const seg of cleaned.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') baseParts.pop();
    else baseParts.push(seg);
  }
  return baseParts.join('/');
}

function isOnOffEnabled(el: El): boolean {
  const val = wordAttr(el, 'val');
  return val === undefined || !['0', 'false', 'off'].includes(val.toLowerCase());
}

function parseExplicitVanish(rPr: El | undefined): boolean | undefined {
  const vanish = findChildW(rPr, 'vanish');
  return vanish ? isOnOffEnabled(vanish) : undefined;
}

interface StyleInfo {
  basedOn?: string;
  vanish?: boolean;
}

function readVanishStyles(xmlText: string | undefined, parser: DOMParser): {
  defaultVanish: boolean;
  defaultParagraphStyle?: string;
  styles: Map<string, StyleInfo>;
} {
  const styles = new Map<string, StyleInfo>();
  let defaultVanish = false;
  let defaultParagraphStyle: string | undefined;
  if (!xmlText) return { defaultVanish, defaultParagraphStyle, styles };

  const doc = parser.parseFromString(xmlText, 'application/xml');
  const root = doc.documentElement as unknown as El | null;
  if (!root) return { defaultVanish, defaultParagraphStyle, styles };

  const docDefaults = findChildW(root, 'docDefaults');
  const rPrDefault = findChildW(docDefaults, 'rPrDefault');
  const defRPr = findChildW(rPrDefault, 'rPr');
  if (parseExplicitVanish(defRPr) === true) defaultVanish = true;

  for (const st of childElements(root)) {
    if (!isW(st, 'style')) continue;
    const styleId = wordAttr(st, 'styleId');
    if (!styleId) continue;
    const type = wordAttr(st, 'type');
    const isDef = wordAttr(st, 'default');
    if (type === 'paragraph' && isDef && ['1', 'true', 'on'].includes(isDef.toLowerCase())) {
      defaultParagraphStyle = styleId;
    }
    const basedOnEl = findChildW(st, 'basedOn');
    const basedOn = basedOnEl ? wordAttr(basedOnEl, 'val') : undefined;
    const rPr = findChildW(st, 'rPr');
    styles.set(styleId, { basedOn, vanish: parseExplicitVanish(rPr) });
  }

  return { defaultVanish, defaultParagraphStyle, styles };
}

function resolveStyleChainVanish(
  styleId: string | undefined,
  styles: Map<string, StyleInfo>,
): boolean | undefined {
  let cur = styleId;
  const seen = new Set<string>();
  while (cur && !seen.has(cur)) {
    seen.add(cur);
    const info = styles.get(cur);
    if (!info) break;
    if (info.vanish !== undefined) return info.vanish;
    cur = info.basedOn;
  }
  return undefined;
}

function buildSummary(r: Omit<ScrubDocxReport, 'summary'>): string {
  const parts: string[] = [];
  const plural = (n: number, singular: string, pluralForm = `${singular}s`): string =>
    `${n} ${n === 1 ? singular : pluralForm}`;

  if (r.trackedChangesRemoved > 0) parts.push(`accepted ${plural(r.trackedChangesRemoved, 'tracked change')}`);
  if (r.trackRevisionsDisabled) parts.push('turned off Track Changes');
  if (r.commentsRemoved > 0) {
    parts.push(`removed ${plural(r.commentsRemoved, 'comment')}`);
  } else if (r.commentPartsRemoved > 0) {
    parts.push(`removed ${plural(r.commentPartsRemoved, 'comment/people part')}`);
  }
  if (r.propertiesCleared > 0) parts.push(`cleared ${plural(r.propertiesCleared, 'document property', 'document properties')}`);
  if (r.customPropertiesRemoved) parts.push('removed custom properties');
  if (r.thumbnailRemoved) parts.push('removed document thumbnail');
  if (r.rsidsRemoved > 0) parts.push(`removed ${plural(r.rsidsRemoved, 'revision session ID')}`);
  if (r.customXmlStoresRemoved > 0) parts.push(`removed ${plural(r.customXmlStoresRemoved, 'unbound custom XML store')}`);
  if (r.hiddenTextRunsRemoved > 0) parts.push(`removed ${plural(r.hiddenTextRunsRemoved, 'hidden text run')}`);

  if (parts.length === 0) {
    if (r.hiddenTextRunsFound > 0) {
      return `No hidden metadata or tracked changes were found; document verified clean (${plural(r.hiddenTextRunsFound, 'hidden text run')} left intact).`;
    }
    return 'No hidden metadata or tracked changes were found; document verified clean.';
  }

  let sentence = parts[0]!.charAt(0).toUpperCase() + parts[0]!.slice(1);
  if (parts.length === 2) {
    sentence += ` and ${parts[1]}`;
  } else if (parts.length > 2) {
    sentence += `, ${parts.slice(1, -1).join(', ')}, and ${parts[parts.length - 1]}`;
  }
  sentence += '.';

  if (r.hiddenTextRunsFound > 0 && r.hiddenTextRunsRemoved === 0) {
    sentence += ` Found ${plural(r.hiddenTextRunsFound, 'hidden text run')} (preserved; enable hidden-text removal to strip).`;
  }
  return sentence;
}

function findEntryByLower(files: Map<string, Uint8Array>, lowerPath: string): string | undefined {
  for (const name of files.keys()) {
    if (name.toLowerCase() === lowerPath) return name;
  }
  return undefined;
}

function decodeText(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes);
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes);
  }
  return new TextDecoder('utf-8').decode(bytes);
}

/**
 * Scrub confidential metadata, comments, tracked changes, RSIDs, custom/thumbnail
 * parts, unbound customXml stores, and (optionally) hidden `w:vanish` text from
 * a `.docx` file entirely in the browser.
 */
export async function scrubDocx(docxBytes: Uint8Array, options: ScrubDocxOptions = {}): Promise<ScrubDocxResult> {
  const removeHiddenText = options.removeHiddenText === true;
  const files = await unzip(docxBytes);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();
  const encoder = new TextEncoder();

  const report: Omit<ScrubDocxReport, 'summary'> = {
    trackedChangesRemoved: 0,
    trackRevisionsDisabled: false,
    commentsRemoved: 0,
    commentPartsRemoved: 0,
    propertiesCleared: 0,
    customPropertiesRemoved: false,
    thumbnailRemoved: false,
    rsidsRemoved: 0,
    customXmlStoresRemoved: 0,
    customXmlStoresPreserved: 0,
    hiddenTextRunsFound: 0,
    hiddenTextRunsRemoved: 0,
  };

  const removedPartsLower = new Set<string>();
  const markRemoved = (partName: string): void => {
    const actual = findEntryByLower(files, partName.toLowerCase());
    if (!actual) return;
    files.delete(actual);
    removedPartsLower.add(actual.toLowerCase());
    const rels = findEntryByLower(files, relsPathFor(actual).toLowerCase());
    if (rels) {
      files.delete(rels);
      removedPartsLower.add(rels.toLowerCase());
    }
  };

  // 1. Identify comment/people, properties, thumbnail, and main/styles parts via relationships AND naming.
  const commentTargets = new Set<string>();
  const thumbnailTargets = new Set<string>();
  const customTargets = new Set<string>();
  const coreTargets = new Set<string>();
  const appTargets = new Set<string>();
  let mainDocLower: string | undefined;
  const stylesByOwner = new Map<string, string>();

  for (const [name, bytes] of files.entries()) {
    if (!name.toLowerCase().endsWith('.rels')) continue;
    const owner = ownerPartForRels(name);
    const ownerLower = owner.toLowerCase();
    const doc = parser.parseFromString(decodeText(bytes), 'application/xml');
    const root = doc.documentElement as unknown as El | null;
    if (!root) continue;
    for (const rel of childElements(root)) {
      if (rel.localName !== 'Relationship') continue;
      if ((rel.getAttribute('TargetMode') ?? '').toLowerCase() === 'external') continue;
      const type = rel.getAttribute('Type') ?? '';
      const suffix = type.slice(type.lastIndexOf('/') + 1);
      const target = rel.getAttribute('Target') ?? '';
      if (!target) continue;
      const resolved = resolveTarget(owner, target).toLowerCase();
      if (COMMENT_REL_SUFFIXES.has(suffix)) commentTargets.add(resolved);
      if (suffix === 'thumbnail') thumbnailTargets.add(resolved);
      if (suffix === 'custom-properties') customTargets.add(resolved);
      if (suffix === 'core-properties') coreTargets.add(resolved);
      if (suffix === 'extended-properties') appTargets.add(resolved);
      if (ownerLower === '' && suffix === 'officeDocument' && !mainDocLower) mainDocLower = resolved;
      if (suffix === 'styles' && !stylesByOwner.has(ownerLower)) stylesByOwner.set(ownerLower, resolved);
    }
  }

  for (const name of Array.from(files.keys())) {
    const lower = name.toLowerCase();
    if (COMMENT_PART_RE.test(lower) || commentTargets.has(lower)) {
      const doc = parser.parseFromString(decodeText(files.get(name)!), 'application/xml');
      const root = doc.documentElement as unknown as El | null;
      if (root) {
        for (const c of childElements(root)) {
          if (isW(c, 'comment')) report.commentsRemoved++;
        }
      }
      markRemoved(name);
      report.commentPartsRemoved++;
    } else if (/^docprops\/custom\.xml$/i.test(lower) || customTargets.has(lower)) {
      markRemoved(name);
      report.customPropertiesRemoved = true;
    } else if (/^docprops\/thumbnail\.[^/]+$/i.test(lower) || thumbnailTargets.has(lower)) {
      markRemoved(name);
      report.thumbnailRemoved = true;
    }
  }

  // 2. Clear identifying fields in core-properties and extended-properties parts.
  for (const name of Array.from(files.keys())) {
    const lower = name.toLowerCase();
    if (lower === 'docprops/core.xml' || coreTargets.has(lower)) {
      const doc = parser.parseFromString(decodeText(files.get(name)!), 'application/xml');
      const root = doc.documentElement as unknown as El | null;
      if (!root) continue;
      let changed = false;
      for (const child of childElements(root)) {
        if (CORE_CLEAR_FIELDS.has(child.localName ?? '')) {
          root.removeChild(child);
          report.propertiesCleared++;
          changed = true;
        }
      }
      if (changed) files.set(name, encoder.encode(serializer.serializeToString(doc)));
    } else if (lower === 'docprops/app.xml' || appTargets.has(lower)) {
      const doc = parser.parseFromString(decodeText(files.get(name)!), 'application/xml');
      const root = doc.documentElement as unknown as El | null;
      if (!root) continue;
      let changed = false;
      for (const child of childElements(root)) {
        if (APP_CLEAR_FIELDS.has(child.localName ?? '')) {
          root.removeChild(child);
          report.propertiesCleared++;
          changed = true;
        }
      }
      if (changed) files.set(name, encoder.encode(serializer.serializeToString(doc)));
    }
  }

  // 3. Parse styles for hidden-text (w:vanish) inheritance before scrubbing styles.xml.
  const stylesLower = (mainDocLower ? stylesByOwner.get(mainDocLower) : undefined) ?? 'word/styles.xml';
  const stylesPart = findEntryByLower(files, stylesLower) ?? findEntryByLower(files, 'word/styles.xml');
  const styleInfo = readVanishStyles(stylesPart ? decodeText(files.get(stylesPart)!) : undefined, parser);

  // 4. Scrub every word/**/*.xml part: tracked changes, comment anchors, RSIDs,
  //    trackRevisions, collect bound customXml storeItemIDs, and detect/remove hidden text.
  const boundStoreIds = new Set<string>();
  const wordParts = [...files.keys()].filter((name) => /^word\/.+\.xml$/i.test(name));

  for (const partName of wordParts) {
    const rawXml = decodeText(files.get(partName)!);
    const hasTracked = partHasTrackedChanges(rawXml);
    const doc = parser.parseFromString(rawXml, 'application/xml');
    const root = doc.documentElement as unknown as El | null;
    if (!root) continue;

    let dirty = false;

    if (hasTracked) {
      // Count tracked-change elements before accepting.
      const countWalk = (el: El): void => {
        for (const c of childElements(el)) {
          if (isW(c) && TRACKED_ELEMENT_NAMES.has(c.localName ?? '')) {
            report.trackedChangesRemoved++;
          }
          countWalk(c);
        }
      };
      countWalk(root);
      acceptChangesInElement(root);
      dirty = true;
    }

    // Collect bound dataBinding storeItemIDs and strip comment anchors, RSIDs, trackRevisions, <w:rsids>, <w:rsid>.
    const cleanTree = (el: El): void => {
      // Strip w:rsid* attributes on this element.
      const toRemoveAttrs: Attr[] = [];
      for (let i = 0; i < el.attributes.length; i++) {
        const attr = el.attributes.item(i);
        if (!attr) continue;
        if (/^rsid/i.test(attr.localName ?? '') && (isWordNs(attr.namespaceURI) || attr.namespaceURI === null || attr.namespaceURI === '')) {
          toRemoveAttrs.push(attr);
        }
      }
      for (const attr of toRemoveAttrs) {
        el.removeAttributeNode(attr);
        report.rsidsRemoved++;
        dirty = true;
      }

      if (isW(el, 'dataBinding')) {
        const storeId = wordAttr(el, 'storeItemID');
        if (storeId) boundStoreIds.add(storeId.trim().toLowerCase());
      }

      for (const child of childElements(el)) {
        if (isW(child, 'trackRevisions')) {
          el.removeChild(child);
          report.trackRevisionsDisabled = true;
          dirty = true;
          continue;
        }
        if (isW(child, 'rsids')) {
          const innerCount = childElements(child).length;
          report.rsidsRemoved += Math.max(1, innerCount);
          el.removeChild(child);
          dirty = true;
          continue;
        }
        if (isW(child, 'rsid')) {
          report.rsidsRemoved++;
          el.removeChild(child);
          dirty = true;
          continue;
        }
        if (isW(child, 'commentRangeStart') || isW(child, 'commentRangeEnd')) {
          el.removeChild(child);
          dirty = true;
          continue;
        }
        if (isW(child, 'commentReference')) {
          el.removeChild(child);
          dirty = true;
          continue;
        }
        cleanTree(child);
        // Remove empty comment-reference wrapper runs (keep any run with real content).
        if (isW(child, 'r')) {
          const remaining = childElements(child).filter((c) => !isW(c, 'rPr'));
          if (remaining.length === 0) {
            const rPr = findChildW(child, 'rPr');
            const rStyle = findChildW(rPr, 'rStyle');
            const styleVal = rStyle ? wordAttr(rStyle, 'val') : undefined;
            if (styleVal && /^commentreference$/i.test(styleVal)) {
              el.removeChild(child);
              dirty = true;
            }
          }
        }
      }
    };
    cleanTree(root);

    // Detect (and optionally remove) hidden text runs (w:vanish) while ignoring paragraph-mark rPr.
    const processVanish = (el: El, pStyle: string | undefined): void => {
      let currentPStyle = pStyle;
      if (isW(el, 'p')) {
        const pPr = findChildW(el, 'pPr');
        const ps = findChildW(pPr, 'pStyle');
        currentPStyle = (ps ? wordAttr(ps, 'val') : undefined) ?? styleInfo.defaultParagraphStyle;
      }

      for (const child of childElements(el)) {
        if (isWordNs(child.namespaceURI) && child.localName === 'pPr') continue; // Never treat paragraph-mark vanish as hidden text
        if (isWordNs(child.namespaceURI) && child.localName === 'r') {
          const run: El = child;
          const rPr = findChildW(run, 'rPr');
          const tNodes = childElements(run).filter((c) => isWordNs(c.namespaceURI) && c.localName === 't');
          const hasNonEmptyText = tNodes.some((t) => (t.textContent ?? '').length > 0);
          if (hasNonEmptyText) {
            const rStyleEl = findChildW(rPr, 'rStyle');
            const rStyleId = rStyleEl ? wordAttr(rStyleEl, 'val') : undefined;
            const explicit = parseExplicitVanish(rPr);
            const fromCharStyle = resolveStyleChainVanish(rStyleId, styleInfo.styles);
            const fromParaStyle = resolveStyleChainVanish(currentPStyle, styleInfo.styles);
            const isHidden = explicit ?? fromCharStyle ?? fromParaStyle ?? styleInfo.defaultVanish;
            if (isHidden) {
              report.hiddenTextRunsFound++;
              if (removeHiddenText) {
                for (const t of tNodes) run.removeChild(t);
                report.hiddenTextRunsRemoved++;
                const left = childElements(run).filter((c) => !(isWordNs(c.namespaceURI) && c.localName === 'rPr'));
                if (left.length === 0) el.removeChild(run);
                dirty = true;
              }
            }
          }
          continue;
        }
        processVanish(child, currentPStyle);
      }
    };
    processVanish(root, styleInfo.defaultParagraphStyle);

    if (dirty) {
      files.set(partName, encoder.encode(serializer.serializeToString(doc)));
    }
  }

  // 5. Remove unbound customXml stores while preserving bound ones (including nested subdirectories).
  const preservedCustomXmlLower = new Set<string>();
  const customXmlItemRe = /^customxml\/.+\.xml$/i;
  const customXmlPropsRe = /^customxml\/(?:.*\/)?itemprops\d*\.xml$/i;
  const customXmlItems = Array.from(files.keys()).filter(
    (name) => customXmlItemRe.test(name) && !customXmlPropsRe.test(name) && !name.toLowerCase().endsWith('.rels'),
  );

  for (const itemPath of customXmlItems) {
    let propsPath: string | undefined;
    let storeId: string | undefined;
    const itemRelsPath = findEntryByLower(files, relsPathFor(itemPath).toLowerCase());
    if (itemRelsPath) {
      const relsDoc = parser.parseFromString(decodeText(files.get(itemRelsPath)!), 'application/xml');
      const relsRoot = relsDoc.documentElement as unknown as El | null;
      if (relsRoot) {
        for (const rel of childElements(relsRoot)) {
          if (rel.localName !== 'Relationship') continue;
          const type = rel.getAttribute('Type') ?? '';
          if (!type.endsWith('/customXmlProps')) continue;
          const target = rel.getAttribute('Target') ?? '';
          if (!target) continue;
          propsPath = findEntryByLower(files, resolveTarget(itemPath, target).toLowerCase());
          break;
        }
      }
    }
    if (propsPath) {
      const propsDoc = parser.parseFromString(decodeText(files.get(propsPath)!), 'application/xml');
      const propsRoot = propsDoc.documentElement as unknown as El | null;
      if (propsRoot) {
        for (let i = 0; i < propsRoot.attributes.length; i++) {
          const a = propsRoot.attributes.item(i);
          if (a && a.localName === 'itemID') {
            storeId = a.value.trim().toLowerCase();
            break;
          }
        }
      }
    }

    if (storeId && boundStoreIds.has(storeId)) {
      preservedCustomXmlLower.add(itemPath.toLowerCase());
      if (propsPath) preservedCustomXmlLower.add(propsPath.toLowerCase());
      if (itemRelsPath) preservedCustomXmlLower.add(itemRelsPath.toLowerCase());
      report.customXmlStoresPreserved++;
    } else {
      markRemoved(itemPath);
      if (propsPath) markRemoved(propsPath);
      report.customXmlStoresRemoved++;
    }
  }

  // Remove any orphaned customXml/itemProps*.xml not belonging to a preserved store.
  for (const name of Array.from(files.keys())) {
    const lower = name.toLowerCase();
    if (customXmlPropsRe.test(lower) && !preservedCustomXmlLower.has(lower)) {
      markRemoved(name);
    }
  }

  // 6. Clean dangling relationships across remaining .rels parts.
  if (removedPartsLower.size > 0) {
    for (const [name, bytes] of Array.from(files.entries())) {
      if (!name.toLowerCase().endsWith('.rels')) continue;
      const owner = ownerPartForRels(name);
      const doc = parser.parseFromString(decodeText(bytes), 'application/xml');
      const root = doc.documentElement as unknown as El | null;
      if (!root) continue;
      let changed = false;
      for (const rel of childElements(root)) {
        if (rel.localName !== 'Relationship') continue;
        if ((rel.getAttribute('TargetMode') ?? '').toLowerCase() === 'external') continue;
        const target = rel.getAttribute('Target') ?? '';
        if (!target) continue;
        const resolved = resolveTarget(owner, target).toLowerCase();
        if (removedPartsLower.has(resolved)) {
          root.removeChild(rel);
          changed = true;
        }
      }
      if (changed) files.set(name, encoder.encode(serializer.serializeToString(doc)));
    }

    // 7. Clean dangling <Override> entries in [Content_Types].xml.
    const ctPart = findEntryByLower(files, '[content_types].xml');
    if (ctPart) {
      const doc = parser.parseFromString(decodeText(files.get(ctPart)!), 'application/xml');
      const root = doc.documentElement as unknown as El | null;
      if (root) {
        let changed = false;
        for (const entry of childElements(root)) {
          if (entry.localName !== 'Override') continue;
          const partName = (entry.getAttribute('PartName') ?? '').replace(/^\//, '').toLowerCase();
          if (removedPartsLower.has(partName)) {
            root.removeChild(entry);
            changed = true;
          }
        }
        if (changed) files.set(ctPart, encoder.encode(serializer.serializeToString(doc)));
      }
    }
  }

  const docx = await zip(files);
  return {
    docx,
    report: {
      ...report,
      summary: buildSummary(report),
    },
  };
}
