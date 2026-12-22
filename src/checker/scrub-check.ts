/**
 * Independent Checker gate for metadata-scrubbed Word (.docx) exports.
 *
 * Re-reads both the original document and the scrubbed output from raw bytes
 * with zero imports from `src/producer/` or `src/app/` (and zero `jszip`,
 * `pdf-lib`, or `docxodus`). Fails closed unless:
 *   1. `scrub-content-intact`: every visible character, formatting bit, clause
 *      number, hyperlink, ink mark, shape type, and part matches the accepted
 *      original (minus `CHAR.isText` `FORMAT.hidden` chars when `removeHiddenText: true`).
 *   2. `scrub-metadata-clean`: zero tracked changes (Transitional & Strict OOXML),
 *      `<w:trackRevisions/>`, comment/people parts/rels/anchors, identifying
 *      `core.xml`/`app.xml` fields (by default path or relationship), `custom.xml`,
 *      thumbnail, `w:rsid*` attributes/`<w:rsid>`/`<w:rsids>`, unbound `customXml/`
 *      stores (including nested subdirectories), and (when `removeHiddenText: true`)
 *      zero remaining `w:vanish` text (Transitional & Strict OOXML, case-insensitive).
 *   3. `scrub-structure`: `structureProblems(scrubPkg)` is empty.
 */
import { NS } from '../common/namespaces';
import { compareStories } from './compare-text';
import { completenessFailure, coverageNote, unreadText } from './completeness';
import { formattingFailure, leftoverTrackedChanges, numberingFailure, otherFormsFailure } from './detail-checks';
import { FORMAT } from './formatting';
import { DocxPackage, isRelsPart, isXmlPart, PackageError } from './package';
import { CHECK_TITLES, CHECKS_FOR, type CheckFailure, type CheckId, type CheckReport, type CheckResult } from './report';
import { CHAR, readStories, type LinkSpan, type Para, type Story, type StoryReading } from './stories';
import { structureProblems } from './structure';
import { attribute, descendants, type XmlElement } from './xml';

const W = NS.w;
const W_STRICT = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
const isWordNs = (ns: string): boolean => ns === W || ns === W_STRICT;

const COMMENT_PART_RE = /^word\/(?:comments|commentsExtended|commentsIds|commentsExtensible|people)(?:\d*)\.xml$/i;
const COMMENT_REL_SUFFIXES = new Set(['comments', 'commentsExtended', 'commentsIds', 'commentsExtensible', 'people']);
const CUSTOM_XML_ITEM_RE = /^customxml\/.+\.xml$/i;
const CUSTOM_XML_PROPS_RE = /^customxml\/(?:.*\/)?itemprops\d*\.xml$/i;
const TRACKED_ELEMENT_NAMES = new Set([
  'ins',
  'del',
  'moveFrom',
  'moveTo',
  'delText',
  'delInstrText',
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
  'moveFromRangeStart',
  'moveFromRangeEnd',
  'moveToRangeStart',
  'moveToRangeEnd',
  'customXmlInsRangeStart',
  'customXmlInsRangeEnd',
  'customXmlDelRangeStart',
  'customXmlDelRangeEnd',
  'customXmlMoveFromRangeStart',
  'customXmlMoveFromRangeEnd',
  'customXmlMoveToRangeStart',
  'customXmlMoveToRangeEnd',
]);
const CORE_FORBIDDEN_FIELDS = new Set([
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
const APP_FORBIDDEN_FIELDS = new Set([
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

export interface ScrubDocxCheckInput {
  /** Original `.docx` bytes before scrubbing. */
  originalDocx: Uint8Array;
  /** Scrubbed `.docx` bytes produced by the scrubber. */
  scrubbedDocx: Uint8Array;
  /** Whether hidden text (`w:vanish`) removal was requested. Defaults to `false`. */
  removeHiddenText?: boolean;
}

const pass = (id: CheckId, note?: string): CheckResult => ({ id, title: CHECK_TITLES[id], passed: true, note });
const fail = (id: CheckId, failure: CheckFailure): CheckResult => ({ id, title: CHECK_TITLES[id], passed: false, failure });

function describeError(error: unknown): string {
  if (error instanceof PackageError) return error.message;
  return error instanceof Error ? error.message : String(error);
}

function compareLinks(expected: string[], found: string[]): CheckFailure | undefined {
  for (let i = 0; i < Math.max(expected.length, found.length); i++) {
    if (expected[i] === found[i]) continue;
    return {
      message: 'A hyperlink differs from the original document (in the words it covers or where it points).',
      where: `hyperlink ${i + 1}`,
      expected: expected[i] ?? '(no further hyperlinks)',
      found: found[i] ?? '(no further hyperlinks)',
    };
  }
  return undefined;
}

function compareParagraphLinks(expected: Story[], actual: Story[]): CheckFailure | undefined {
  const actualByKey = new Map(actual.map((s) => [s.key, s]));
  for (const wantStory of expected) {
    const gotStory = actualByKey.get(wantStory.key);
    if (!gotStory) continue;
    for (let i = 0; i < wantStory.details.length; i++) {
      const wantPara = wantStory.details[i]!;
      const gotPara = gotStory.details[i];
      if (!gotPara) continue;
      const wantList = (wantPara.links ?? []).map((l) => `"${wantPara.text.slice(l.start, l.end)}" links to${l.target}`);
      const gotList = (gotPara.links ?? []).map((l) => `"${gotPara.text.slice(l.start, l.end)}" links to${l.target}`);
      const failure = compareLinks(wantList, gotList);
      if (failure) {
        return { ...failure, where: `${wantStory.label}, paragraph ${i + 1}` };
      }
    }
  }
  return undefined;
}

function compareInks(expected: string[], found: string[]): CheckFailure | undefined {
  if (expected.length === found.length && expected.every((ink, i) => ink === found[i])) return undefined;
  return {
    message: 'Handwriting (pen strokes) differs from the original document.',
    expected: `${expected.length} pen mark(s), unchanged`,
    found: `${found.length} pen mark(s), not the same`,
  };
}

function compareShapeTypes(expected: string[], found: string[]): CheckFailure | undefined {
  const lost = found.filter((id) => !expected.includes(id));
  if (lost.length === 0) return undefined;
  return {
    message: 'A drawing lost its shape template from the original document.',
    expected: 'every shape template present',
    found: `missing: ${lost.join(', ')}`,
  };
}

function stripHiddenTextFromPara(para: Para): Para {
  const keepMap = new Int32Array(para.text.length + 1);
  let text = '';
  let meta = '';
  let outIdx = 0;
  for (let i = 0; i < para.text.length; i++) {
    keepMap[i] = outIdx;
    const code = para.meta.charCodeAt(i);
    // Match Producer contract: remove hidden real text (w:t), preserve non-text markers (tabs/breaks/fields/notes).
    if ((code & FORMAT.hidden) !== 0 && (code & CHAR.isText) !== 0) continue;
    text += para.text[i]!;
    // Clear hidden bit on kept non-text markers for formatting comparison.
    meta += String.fromCharCode(code & ~FORMAT.hidden);
    outIdx++;
  }
  keepMap[para.text.length] = outIdx;

  let links: LinkSpan[] | undefined;
  if (para.links && para.links.length > 0) {
    const mapped: LinkSpan[] = [];
    for (const span of para.links) {
      const start = keepMap[Math.min(span.start, para.text.length)]!;
      const end = keepMap[Math.min(span.end, para.text.length)]!;
      if (end > start) {
        mapped.push({ start, end, target: span.target });
      }
    }
    if (mapped.length > 0) links = mapped;
  }

  return { ...para, text, meta, links };
}

function clearHiddenBitOnMarkers(stories: Story[]): Story[] {
  return stories.map((story) => ({
    ...story,
    details: story.details.map((para) => {
      if (para.meta.length === 0) return para;
      let meta = '';
      for (let i = 0; i < para.meta.length; i++) {
        const code = para.meta.charCodeAt(i);
        meta += (code & CHAR.isText) === 0 ? String.fromCharCode(code & ~FORMAT.hidden) : para.meta[i]!;
      }
      return { ...para, meta };
    }),
  }));
}

function stripHiddenFromStories(stories: Story[]): Story[] {
  return stories.map((story) => {
    const details: Para[] = [];
    const paragraphs: string[] = [];
    for (const para of story.details) {
      if (para.meta.length === 0) {
        details.push(para);
        paragraphs.push(para.text);
        continue;
      }
      const stripped = stripHiddenTextFromPara(para);
      details.push(stripped);
      paragraphs.push(stripped.text);
    }
    return { ...story, details, paragraphs };
  });
}

function wordAttrAny(el: XmlElement, localName: string): string | undefined {
  for (const [k, v] of el.attributes.entries()) {
    const sep = k.indexOf('|');
    const ns = sep >= 0 ? k.slice(0, sep) : '';
    const local = sep >= 0 ? k.slice(sep + 1) : k;
    if (local === localName && (ns === '' || isWordNs(ns))) return v;
  }
  return undefined;
}

function findChildWord(el: XmlElement | undefined, name: string): XmlElement | undefined {
  if (!el) return undefined;
  return el.children.find((c) => isWordNs(c.ns) && c.name === name);
}

function isOnOffEnabledInsensitive(el: XmlElement): boolean {
  const val = wordAttrAny(el, 'val');
  return val === undefined || !['0', 'false', 'off'].includes(val.toLowerCase());
}

function parseExplicitVanish(rPr: XmlElement | undefined): boolean | undefined {
  const vanish = findChildWord(rPr, 'vanish');
  return vanish ? isOnOffEnabledInsensitive(vanish) : undefined;
}

interface VanishStyleSheet {
  defaultVanish: boolean;
  defaultParagraphStyle?: string;
  styles: Map<string, { basedOn?: string; vanish?: boolean }>;
}

/**
 * Self-contained style sheet resolver for `w:vanish` that supports both
 * Transitional and Strict OOXML namespaces and case-insensitive `w:val` values.
 */
function readVanishStyles(pkg: DocxPackage): VanishStyleSheet {
  const styles = new Map<string, { basedOn?: string; vanish?: boolean }>();
  let defaultVanish = false;
  let defaultParagraphStyle: string | undefined;

  let stylesPart: string | undefined;
  try {
    const mainPart = pkg.mainDocumentPart();
    stylesPart = pkg.relationshipsOfType(mainPart, 'styles')[0]?.partName;
  } catch {
    stylesPart = undefined;
  }
  if (!stylesPart || !pkg.has(stylesPart)) {
    stylesPart = pkg.partNames.find((p) => p.toLowerCase() === 'word/styles.xml');
  }
  if (!stylesPart || !pkg.has(stylesPart)) {
    return { defaultVanish, defaultParagraphStyle, styles };
  }

  const root = pkg.xml(stylesPart);
  const docDefaults = findChildWord(root, 'docDefaults');
  const rPrDefault = findChildWord(docDefaults, 'rPrDefault');
  const defRPr = findChildWord(rPrDefault, 'rPr');
  if (parseExplicitVanish(defRPr) === true) defaultVanish = true;

  for (const st of root.children) {
    if (!isWordNs(st.ns) || st.name !== 'style') continue;
    const styleId = wordAttrAny(st, 'styleId');
    if (!styleId) continue;
    const type = wordAttrAny(st, 'type');
    const isDef = wordAttrAny(st, 'default');
    if (type === 'paragraph' && isDef && ['1', 'true', 'on'].includes(isDef.toLowerCase())) {
      defaultParagraphStyle = styleId;
    }
    const basedOnEl = findChildWord(st, 'basedOn');
    const basedOn = basedOnEl ? wordAttrAny(basedOnEl, 'val') : undefined;
    const rPr = findChildWord(st, 'rPr');
    styles.set(styleId, { basedOn, vanish: parseExplicitVanish(rPr) });
  }

  return { defaultVanish, defaultParagraphStyle, styles };
}

function resolveStyleChainVanish(styleId: string | undefined, sheet: VanishStyleSheet): boolean | undefined {
  let cur = styleId;
  const seen = new Set<string>();
  while (cur && !seen.has(cur)) {
    seen.add(cur);
    const info = sheet.styles.get(cur);
    if (!info) break;
    if (info.vanish !== undefined) return info.vanish;
    cur = info.basedOn;
  }
  return undefined;
}

function findHiddenRunsInPart(root: XmlElement, sheet: VanishStyleSheet): string | undefined {
  const walk = (el: XmlElement, pStyle: string | undefined): string | undefined => {
    let currentPStyle = pStyle;
    if (isWordNs(el.ns) && el.name === 'p') {
      const pPr = findChildWord(el, 'pPr');
      const ps = findChildWord(pPr, 'pStyle');
      currentPStyle = (ps ? wordAttrAny(ps, 'val') : undefined) ?? sheet.defaultParagraphStyle;
    }

    for (const c of el.children) {
      if (isWordNs(c.ns) && c.name === 'pPr') continue;
      if (isWordNs(c.ns) && c.name === 'r') {
        const rPr = findChildWord(c, 'rPr');
        const hasVisibleText = c.children.some((t) => isWordNs(t.ns) && t.name === 't' && t.text.length > 0);
        if (hasVisibleText) {
          const rStyleEl = findChildWord(rPr, 'rStyle');
          const rStyleId = rStyleEl ? wordAttrAny(rStyleEl, 'val') : undefined;
          const explicit = parseExplicitVanish(rPr);
          const fromCharStyle = resolveStyleChainVanish(rStyleId, sheet);
          const fromParaStyle = resolveStyleChainVanish(currentPStyle, sheet);
          const isHidden = explicit ?? fromCharStyle ?? fromParaStyle ?? sheet.defaultVanish;
          if (isHidden) {
            return 'Hidden text (w:vanish) remains in the scrubbed document.';
          }
        }
        continue;
      }
      const nested = walk(c, currentPStyle);
      if (nested) return nested;
    }
    return undefined;
  };
  return walk(root, sheet.defaultParagraphStyle);
}

function checkMetadataClean(scrubPkg: DocxPackage, scrubbedReading: StoryReading, removeHiddenText: boolean): CheckFailure | undefined {
  // 1. Tracked changes (Transitional via shared helper + Strict OOXML scanned below)
  const tracked = leftoverTrackedChanges(scrubPkg);
  if (tracked.length > 0) return { message: tracked[0]! };

  // 2. Comment / people / custom.xml / core.xml / app.xml / thumbnail parts & relationships
  const coreTargets = new Set<string>();
  const appTargets = new Set<string>();
  const customTargets = new Set<string>();
  const sources = ['', ...scrubPkg.partNames.filter((p) => !isRelsPart(p))];
  for (const source of sources) {
    for (const rel of scrubPkg.relationships(source)) {
      if (rel.external || !rel.partName) continue;
      const suffix = rel.type.slice(rel.type.lastIndexOf('/') + 1);
      const lowerTarget = rel.partName.toLowerCase();
      if (COMMENT_REL_SUFFIXES.has(suffix)) {
        return { message: `A leftover ${suffix} relationship remains in the scrubbed file.` };
      }
      if (suffix === 'thumbnail') {
        return { message: 'A leftover thumbnail relationship remains in the scrubbed file.' };
      }
      if (suffix === 'custom-properties') customTargets.add(lowerTarget);
      if (suffix === 'core-properties') coreTargets.add(lowerTarget);
      if (suffix === 'extended-properties') appTargets.add(lowerTarget);
    }
  }

  for (const partName of scrubPkg.partNames) {
    const lower = partName.toLowerCase();
    if (COMMENT_PART_RE.test(lower)) {
      return { message: `Leftover comment/people part "${partName}" remains in the scrubbed file.` };
    }
    if (/^docprops\/custom\.xml$/i.test(lower) || customTargets.has(lower)) {
      return { message: `Leftover custom properties part "${partName}" remains in the scrubbed file.` };
    }
    if (/^docprops\/thumbnail\.[^/]+$/i.test(lower)) {
      return { message: `Leftover document thumbnail "${partName}" remains in the scrubbed file.` };
    }
  }

  // 3. Identifying core-properties and extended-properties fields (default paths or relationship targets)
  for (const partName of scrubPkg.partNames) {
    const lower = partName.toLowerCase();
    if (lower === 'docprops/core.xml' || coreTargets.has(lower)) {
      const root = scrubPkg.xml(partName);
      for (const entry of root.children) {
        if (CORE_FORBIDDEN_FIELDS.has(entry.name)) {
          return { message: `Identifying core property "${entry.name}" remains in "${partName}".` };
        }
      }
    } else if (lower === 'docprops/app.xml' || appTargets.has(lower)) {
      const root = scrubPkg.xml(partName);
      for (const entry of root.children) {
        if (APP_FORBIDDEN_FIELDS.has(entry.name)) {
          return { message: `Identifying app property "${entry.name}" remains in "${partName}".` };
        }
      }
    }
  }

  // 4. Scan all word/**/*.xml parts (Transitional & Strict OOXML) for tracked changes,
  //    trackRevisions, comment anchors, RSIDs, bound customXml IDs, and hidden runs.
  const boundStoreIds = new Set<string>();
  const wordParts = scrubPkg.partNames.filter((p) => /^word\/.+\.xml$/i.test(p) && isXmlPart(p));
  const vanishStyles = readVanishStyles(scrubPkg);

  for (const partName of wordParts) {
    const root = scrubPkg.xml(partName);
    const checkAttrs = (el: XmlElement): string | undefined => {
      for (const key of el.attributes.keys()) {
        const sep = key.indexOf('|');
        const ns = sep >= 0 ? key.slice(0, sep) : '';
        const local = sep >= 0 ? key.slice(sep + 1) : key;
        if (/^rsid/i.test(local) && (ns === '' || isWordNs(ns))) {
          return `Leftover revision session ID attribute "${local}" remains in "${partName}".`;
        }
      }
      return undefined;
    };

    const rootAttrProblem = checkAttrs(root);
    if (rootAttrProblem) return { message: rootAttrProblem };

    for (const el of descendants(root)) {
      const attrProblem = checkAttrs(el);
      if (attrProblem) return { message: attrProblem };

      if (isWordNs(el.ns)) {
        if (TRACKED_ELEMENT_NAMES.has(el.name)) {
          return { message: `Leftover tracked-change markup <w:${el.name}> remains in "${partName}".` };
        }
        if (el.name === 'trackRevisions') {
          return { message: `Track Changes is still enabled (<w:trackRevisions>) in "${partName}".` };
        }
        if (el.name === 'rsids' || el.name === 'rsid') {
          return { message: `Leftover revision session ID element <w:${el.name}> remains in "${partName}".` };
        }
        if (el.name === 'commentRangeStart' || el.name === 'commentRangeEnd' || el.name === 'commentReference') {
          return { message: `Leftover comment marker <w:${el.name}> remains in "${partName}".` };
        }
        if (el.name === 'dataBinding') {
          const storeId = attribute(el, el.ns, 'storeItemID') ?? attribute(el, '', 'storeItemID');
          if (storeId) boundStoreIds.add(storeId.trim().toLowerCase());
        }
      }
    }

    if (removeHiddenText) {
      const hiddenProblem = findHiddenRunsInPart(root, vanishStyles);
      if (hiddenProblem) return { message: `${hiddenProblem} (${partName})` };
    }
  }

  // 5. Verify no leftover hidden real text chars in stories reading when removeHiddenText=true
  if (removeHiddenText) {
    for (const story of scrubbedReading.stories) {
      for (const para of story.details) {
        for (let i = 0; i < para.meta.length; i++) {
          const code = para.meta.charCodeAt(i);
          if ((code & FORMAT.hidden) !== 0 && (code & CHAR.isText) !== 0) {
            return { message: `Hidden text remains in ${story.label}.` };
          }
        }
      }
    }
  }

  // 6. Verify no unbound customXml stores remain (including nested subdirectories)
  const customXmlItems = scrubPkg.partNames.filter(
    (p) => CUSTOM_XML_ITEM_RE.test(p) && !CUSTOM_XML_PROPS_RE.test(p) && !isRelsPart(p),
  );
  const allowedPropsLower = new Set<string>();

  for (const itemPath of customXmlItems) {
    const propsRel = scrubPkg.relationships(itemPath).find((r) => !r.external && r.type.endsWith('/customXmlProps'));
    if (!propsRel?.partName || !scrubPkg.has(propsRel.partName)) {
      return { message: `Unbound custom XML store "${itemPath}" remains in the scrubbed file.` };
    }
    const propsRoot = scrubPkg.xml(propsRel.partName);
    let itemId: string | undefined;
    for (const [k, v] of propsRoot.attributes.entries()) {
      const local = k.includes('|') ? k.slice(k.indexOf('|') + 1) : k;
      if (local === 'itemID') {
        itemId = v.trim().toLowerCase();
        break;
      }
    }
    if (!itemId || !boundStoreIds.has(itemId)) {
      return { message: `Unbound custom XML store "${itemPath}" remains in the scrubbed file.` };
    }
    allowedPropsLower.add(propsRel.partName.toLowerCase());
  }

  for (const partName of scrubPkg.partNames) {
    const lower = partName.toLowerCase();
    if (CUSTOM_XML_PROPS_RE.test(lower) && !allowedPropsLower.has(lower)) {
      return { message: `Orphaned custom XML properties part "${partName}" remains in the scrubbed file.` };
    }
  }

  return undefined;
}

/**
 * Independently verify a scrubbed `.docx` against its original pre-scrub
 * bytes. Fails closed on any unreadable package, dropped/altered visible text
 * or formatting, leftover metadata, or structural defect.
 */
export async function checkScrubbedDocx(input: ScrubDocxCheckInput): Promise<CheckReport> {
  const removeHiddenText = input.removeHiddenText === true;
  const failAll = (message: string): CheckReport => ({
    output: 'scrubbed-docx',
    passed: false,
    checks: CHECKS_FOR['scrubbed-docx'].map((id) => fail(id, { message })),
  });

  let origPkg: DocxPackage;
  let scrubPkg: DocxPackage;
  try {
    origPkg = await DocxPackage.open(input.originalDocx);
  } catch (error) {
    return failAll(`The original document could not be opened (${describeError(error)}).`);
  }
  try {
    scrubPkg = await DocxPackage.open(input.scrubbedDocx);
  } catch (error) {
    return failAll(`The scrubbed document could not be opened (${describeError(error)}).`);
  }

  let origReading: StoryReading;
  let scrubReading: StoryReading;
  try {
    origReading = readStories(origPkg, 'accepted');
    scrubReading = readStories(scrubPkg, 'accepted');
  } catch (error) {
    return failAll(`Document text could not be read (${describeError(error)}).`);
  }

  const contentCheck = (): CheckResult => {
    try {
      const expectedStories = removeHiddenText ? stripHiddenFromStories(origReading.stories) : origReading.stories;
      const actualStories = removeHiddenText ? clearHiddenBitOnMarkers(scrubReading.stories) : scrubReading.stories;

      const textFailure =
        compareStories(expectedStories, actualStories, 'original document') ??
        (removeHiddenText
          ? compareParagraphLinks(expectedStories, actualStories)
          : compareLinks(origReading.links, scrubReading.links)) ??
        compareInks(origReading.inks, scrubReading.inks) ??
        compareShapeTypes(origReading.missingShapeTypes, scrubReading.missingShapeTypes);
      if (textFailure) return fail('scrub-content-intact', textFailure);

      const fmtFailure = formattingFailure(expectedStories, actualStories, false);
      if (fmtFailure) return fail('scrub-content-intact', fmtFailure);

      const numFailure =
        numberingFailure(expectedStories, actualStories) ??
        otherFormsFailure(origReading.otherForms, scrubReading.otherForms);
      if (numFailure) return fail('scrub-content-intact', numFailure);

      const unread = unreadText(scrubPkg, [scrubReading], 'scrubbed document');
      const unreadFailure = completenessFailure(unread);
      if (unreadFailure) return fail('scrub-content-intact', unreadFailure);

      return pass('scrub-content-intact', coverageNote(scrubReading.stories));
    } catch (error) {
      return fail('scrub-content-intact', { message: describeError(error) });
    }
  };

  const metadataCheck = (): CheckResult => {
    try {
      const failure = checkMetadataClean(scrubPkg, scrubReading, removeHiddenText);
      if (failure) return fail('scrub-metadata-clean', failure);
      return pass(
        'scrub-metadata-clean',
        removeHiddenText
          ? 'Verified zero tracked changes, comments, identifying properties, RSIDs, unbound custom XML, and hidden text.'
          : 'Verified zero tracked changes, comments, identifying properties, RSIDs, and unbound custom XML.',
      );
    } catch (error) {
      return fail('scrub-metadata-clean', { message: describeError(error) });
    }
  };

  const structureCheck = (): CheckResult => {
    try {
      const problems = structureProblems(scrubPkg);
      if (problems.length > 0) {
        return fail('scrub-structure', {
          message: problems[0]! + (problems.length > 1 ? ` (and ${problems.length - 1} more)` : ''),
        });
      }
      return pass('scrub-structure', 'Word package structure, relationships, and content types verified.');
    } catch (error) {
      return fail('scrub-structure', { message: describeError(error) });
    }
  };

  const checks = [contentCheck(), metadataCheck(), structureCheck()];
  return {
    output: 'scrubbed-docx',
    passed: checks.length === CHECKS_FOR['scrubbed-docx'].length && checks.every((c) => c.passed),
    checks,
  };
}
