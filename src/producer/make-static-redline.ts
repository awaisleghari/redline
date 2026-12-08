/**
 * Producer: build the static redline Word file from the tracked-changes file.
 * Every Word-markup part is converted (body, headers, footers, footnotes,
 * endnotes), the change counts are totalled, and the cover page is added.
 */
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { NS } from '../common/namespaces';
import { unzip, zip } from '../common/zip';
import { acceptTrackedChangesInFiles, hasTrackedChangesInFiles } from './accept-changes';
import { dropUnusedHeadersAndFooters } from './drop-unused-headers';
import { coverPageXml, coverStylesXml, type CoverPageContent } from './cover-page';
import { readOriginal, relationshipTargets, StyleSheet } from './original-reader';
import { convertPart, DEFAULT_STYLE_OPTIONS, DELETED_COLOR, INSERTED_COLOR, PROPERTY_CHANGE_RECORDS, usesDeletionLook, usesInsertionLook, type ChangeCounts, type StaticRedlineStyleOptions } from './static-redline';

const W = NS.w;
const decoder = new TextDecoder();
const encoder = new TextEncoder();

/** Content types of the parts that hold document text and can therefore hold tracked changes. */
const TEXT_PART_TYPES = [
  'wordprocessingml.document.main+xml',
  'wordprocessingml.template.main+xml',
  'ms-word.document.macroEnabled.main+xml',
  'wordprocessingml.header+xml',
  'wordprocessingml.footer+xml',
  'wordprocessingml.footnotes+xml',
  'wordprocessingml.endnotes+xml',
  'wordprocessingml.comments+xml',
];

export interface StaticRedlineOptions {
  originalName: string;
  modifiedName: string;
  /** Date and time of the comparison, already formatted for display. */
  comparedAt: string;
  /** Which uploads contained tracked changes of their own; when not stated, the Producer looks at the original itself. */
  trackedChangesIn?: 'original' | 'modified' | 'both';
  style?: Partial<StaticRedlineStyleOptions>;
}

export interface StaticRedline {
  docx: Uint8Array;
  counts: ChangeCounts;
}

function attributeValue(tag: string, name: string): string | undefined {
  const m = tag.match(new RegExp(`\\b${name}=(?:"([^"]*)"|'([^']*)')`));
  return m?.[1] ?? m?.[2];
}

function findPart(files: Map<string, Uint8Array>, wanted: string): string | undefined {
  if (files.has(wanted)) return wanted;
  const lower = wanted.toLowerCase();
  for (const name of files.keys()) if (name.toLowerCase() === lower) return name;
  return undefined;
}

/** Part names by declared content type, read from [Content_Types].xml. */
function partsOfTypes(contentTypes: string, files: Map<string, Uint8Array>, wanted: string[]): { textParts: string[]; main?: string; styles?: string; numbering?: string } {
  const names = files.keys();
  const overrides = new Map<string, string>();
  for (const tag of contentTypes.match(/<Override\b[^>]*>/gi) ?? []) {
    const part = attributeValue(tag, 'PartName');
    const type = attributeValue(tag, 'ContentType');
    if (part && type) overrides.set(part.replace(/^\//, '').toLowerCase(), type);
  }
  const textParts: string[] = [];
  let main: string | undefined;
  let styles: string | undefined;
  let numbering: string | undefined;
  for (const name of names) {
    const type = overrides.get(name.toLowerCase());
    if (!type) continue;
    if (wanted.some((w) => type.endsWith(w))) textParts.push(name);
    if (/\.(document|template)\.(macroEnabled\.)?main\+xml$/.test(type) || type.endsWith('macroEnabledTemplate.main+xml')) main = name;
  }
  // The styles and numbering are the main document's own: the ones its relationships point to. A file can hold
  // others of the same type (found on real contracts: a template's glossary of building blocks has its own
  // styles), and taking those instead would read every clause number and all formatting from the wrong sheet.
  if (main) {
    const folder = main.slice(0, main.lastIndexOf('/') + 1);
    const relsKey = findPart(files, `${folder}_rels/${main.slice(folder.length)}.rels`);
    const rels = relsKey ? files.get(relsKey) : undefined;
    for (const tag of (rels ? decoder.decode(rels) : '').match(/<Relationship\b[^>]*>/gi) ?? []) {
      const type = attributeValue(tag, 'Type');
      const target = attributeValue(tag, 'Target');
      if (!type || !target || attributeValue(tag, 'TargetMode') === 'External') continue;
      const actual = findPart(files, resolveTarget(folder, target));
      if (!actual) continue;
      const overrideType = overrides.get(actual.toLowerCase());
      if (type.endsWith('/styles') && overrideType?.endsWith('wordprocessingml.styles+xml')) styles = actual;
      if (type.endsWith('/numbering') && overrideType?.endsWith('wordprocessingml.numbering+xml')) numbering = actual;
    }
  }
  return { textParts: textParts.sort(), main, styles, numbering };
}

/** The part a relationship target names: absolute ("/word/styles.xml") or relative to the folder of the part that has the relationship. */
function resolveTarget(folder: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const out: string[] = [];
  for (const piece of (folder + target).split('/')) {
    if (piece === '..') out.pop();
    else if (piece !== '.' && piece !== '') out.push(piece);
  }
  return out.join('/');
}

const isW = (node: Node | null, name: string): node is Element => !!node && node.nodeType === 1 && (node as Element).namespaceURI === W && (node as Element).localName === name;

function firstDescendant(root: Element, name: string): Element | undefined {
  const found = root.getElementsByTagNameNS(W, name);
  return found.length > 0 ? (found.item(0) as Element) : undefined;
}

/**
 * Put the cover page in front of the document, in a section of its own, and
 * make sure the document still starts on a fresh page numbered as before.
 */
function addCoverPage(documentXml: string, content: CoverPageContent, facingPages: boolean): string {
  const parser = new DOMParser();
  const document = parser.parseFromString(documentXml, 'application/xml');
  const root = document.documentElement as unknown as Element;
  const body = firstDescendant(root, 'body');
  if (!body) throw new Error('the document has no body');
  const serializer = new XMLSerializer();

  // The document's first section: page size and margins for the cover; and it must now begin on a new page.
  const firstSection = firstDescendant(body, 'sectPr');
  let pageSetup = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
  if (firstSection) {
    const copied: string[] = [];
    for (let n = firstSection.firstChild; n; n = n.nextSibling) {
      if (isW(n, 'pgSz') || isW(n, 'pgMar')) copied.push(serializer.serializeToString(n as unknown as Parameters<typeof serializer.serializeToString>[0]).replace(/ xmlns:\w+="[^"]*"/g, ''));
    }
    if (copied.length > 0) pageSetup = copied.join('');

    const prefix = firstSection.prefix ?? 'w';
    const children: Element[] = [];
    for (let n = firstSection.firstChild; n; n = n.nextSibling) if (n.nodeType === 1) children.push(n as Element);
    // Schema order inside w:sectPr (the elements relevant here).
    const ORDER = ['headerReference', 'footerReference', 'endnotePr', 'footnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange'];
    const place = (element: Element): void => {
      const rank = ORDER.indexOf(element.localName!);
      const before = children.find((c) => c.namespaceURI === W && ORDER.indexOf(c.localName!) > rank);
      firstSection.insertBefore(element, before ?? null);
    };
    // Being the first section, its "start on" setting had no effect until now.
    const type = children.find((c) => isW(c, 'type'));
    if (type) type.setAttributeNS(W, `${prefix}:val`, 'nextPage');
    // Page numbers: the document's first page keeps the number it had (1 unless it said otherwise).
    let numbering = children.find((c) => isW(c, 'pgNumType'));
    if (!numbering) {
      numbering = document.createElementNS(W, `${prefix}:pgNumType`) as unknown as Element;
      place(numbering);
    }
    if (!numbering.getAttributeNS(W, 'start')) numbering.setAttributeNS(W, `${prefix}:start`, '1');
    // The cover takes the number just before it, so that the numbers run on without a jump. (A jump from one
    // odd number to another makes LibreOffice count a hidden blank page, and "Page 1 of 3" prints as "of 4".)
    // Not in a document laid out in facing pages (odd and even headers, mirrored margins): there the jump is
    // what keeps page 1 a right-hand page, with the odd-page header, as in Word.
    const start = Number(numbering.getAttributeNS(W, 'start'));
    if (!facingPages && Number.isInteger(start) && start >= 1) pageSetup += `<w:pgNumType w:start="${start - 1}"/>`;
  }

  const fragment = parser.parseFromString(`<w:body xmlns:w="${W}">${coverPageXml(content, pageSetup)}</w:body>`, 'application/xml');
  const first = body.firstChild;
  for (let n = (fragment.documentElement as unknown as Element).firstChild; n; n = n.nextSibling) {
    body.insertBefore(document.importNode(n as unknown as Parameters<typeof document.importNode>[0], true) as unknown as Node, first);
  }
  return serializer.serializeToString(document);
}

function addCoverStyles(stylesXml: string): string {
  const defaultStyle = stylesXml.match(/<w:style\b(?=[^>]*w:type="paragraph")(?=[^>]*w:default="(?:1|true|on)")[^>]*>/)?.[0];
  const basedOn = defaultStyle ? attributeValue(defaultStyle, 'w:styleId') : undefined;
  if (!stylesXml.includes('</w:styles>')) throw new Error('the styles part could not be extended');
  return stylesXml.replace('</w:styles>', `${coverStylesXml(basedOn)}</w:styles>`);
}

/**
 * A part that holds no text but can still carry records of changed formatting: the engine tracks a
 * change to a style's own definition (when the two documents define a style of the same name
 * differently) inside the styles part. The static redline keeps the new definition and drops the record.
 */
function removeChangeRecords(xml: string): string {
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  const records: Element[] = [];
  const all = document.getElementsByTagNameNS(W, '*');
  for (let i = 0; i < all.length; i++) {
    const element = all.item(i) as unknown as Element;
    if (PROPERTY_CHANGE_RECORDS.has(element.localName!)) records.push(element);
  }
  if (records.length === 0) return xml;
  for (const record of records) record.parentNode?.removeChild(record);
  return new XMLSerializer().serializeToString(document);
}

export async function makeStaticRedline(trackedChanges: Uint8Array, original: Uint8Array, options: StaticRedlineOptions): Promise<StaticRedline> {
  // The original document: the formatting its text had, and its clause numbers.
  // Tracked changes already in the original count as accepted: its formatting and numbering are read from the accepted copy.
  const originalFiles = await unzip(original, (name) => /\.(xml|rels)$/i.test(name));
  const originalHadTracked = hasTrackedChangesInFiles(originalFiles);
  acceptTrackedChangesInFiles(originalFiles);
  // Headers and footers that no section refers to are not document content (and are not in the tracked-changes file either).
  dropUnusedHeadersAndFooters(originalFiles);
  const origTypesKey = findPart(originalFiles, '[Content_Types].xml');
  const originalTypes = origTypesKey ? originalFiles.get(origTypesKey) : undefined;
  if (!originalTypes) throw new Error('the original document has no content types');
  const originalParts = partsOfTypes(decoder.decode(originalTypes), originalFiles, TEXT_PART_TYPES);
  const text = (files: Map<string, Uint8Array>, name: string | undefined): string | undefined => {
    const actual = name ? findPart(files, name) : undefined;
    return actual ? decoder.decode(files.get(actual)!) : undefined;
  };
  /** The file that lists what a part links to. */
  const relsOf = (part: string): string => `${part.slice(0, part.lastIndexOf('/') + 1)}_rels/${part.slice(part.lastIndexOf('/') + 1)}.rels`;
  const info = readOriginal(
    originalParts.textParts.map((name) => ({ xml: text(originalFiles, name)!, isMain: name === originalParts.main, rels: text(originalFiles, relsOf(name)) })),
    text(originalFiles, originalParts.styles),
    text(originalFiles, originalParts.numbering),
  );

  const files = await unzip(trackedChanges);
  const contentTypesKey = findPart(files, '[Content_Types].xml');
  const contentTypes = contentTypesKey ? files.get(contentTypesKey) : undefined;
  if (!contentTypes) throw new Error('the tracked-changes file has no content types');
  const { textParts, main, styles, numbering } = partsOfTypes(decoder.decode(contentTypes), files, TEXT_PART_TYPES);
  if (!main) throw new Error('the tracked-changes file has no main document part');
  if (!styles) throw new Error('the tracked-changes file has no styles part');

  // If either document itself uses blue double underline, insertions are shown in the alternative colour. The original is
  // looked at as accepted (its own style sheet); the modified document's text is the surviving text in the tracked-changes file (tracked styles).
  const originalStyles = new StyleSheet(text(originalFiles, originalParts.styles));
  const trackedStyles = new StyleSheet(text(files, styles));
  const originalXml = originalParts.textParts.map((name) => text(originalFiles, name)!);
  const trackedXml = textParts.map((name) => decoder.decode(files.get(name)!));
  const alternativeInsertionColor = originalXml.some((xml) => usesInsertionLook(xml, originalStyles, false)) || trackedXml.some((xml) => usesInsertionLook(xml, trackedStyles, true));
  const insertedColor = alternativeInsertionColor ? INSERTED_COLOR.alternative : INSERTED_COLOR.standard;
  // The same for deletions: red struck-through text of the documents' own.
  const alternativeDeletionColor = originalXml.some((xml) => usesDeletionLook(xml, originalStyles, false)) || trackedXml.some((xml) => usesDeletionLook(xml, trackedStyles, true));
  const deletedColor = alternativeDeletionColor ? DELETED_COLOR.alternative : DELETED_COLOR.standard;

  const counts: ChangeCounts = { insertions: 0, deletions: 0, moves: 0, formattingChanges: 0 };
  const converted = new Map<string, string>();
  for (const part of textParts) {
    const result = convertPart(decoder.decode(files.get(part)!), { ...DEFAULT_STYLE_OPTIONS, insertedColor, deletedColor, ...options.style }, { info, styles: trackedStyles, isMain: part === main, linkTarget: relationshipTargets(text(files, relsOf(part))) });
    converted.set(part, result.xml);
    counts.insertions += result.counts.inserted;
    counts.deletions += result.counts.deleted;
    counts.moves += result.counts.movedFrom;
    counts.formattingChanges += result.formattingChanges;
  }

  const stated = options.trackedChangesIn;
  const trackedChangesIn = stated === 'original' || stated === 'modified' || stated === 'both' ? stated : stated === undefined && originalHadTracked ? 'original' : undefined;
  const content: CoverPageContent = { originalName: options.originalName, modifiedName: options.modifiedName, comparedAt: options.comparedAt, ...counts, trackedChangesIn, alternativeInsertionColor, alternativeDeletionColor };
  const settingsPart = [...files.keys()].find((name) => /(^|\/)settings\.xml$/i.test(name));
  const facingPages = settingsPart !== undefined && /<w:(evenAndOddHeaders|mirrorMargins)(?![^>]*w:val="(0|false|off)")[^>]*>/.test(decoder.decode(files.get(settingsPart)!));
  converted.set(main, addCoverPage(converted.get(main)!, content, facingPages));
  for (const [part, xml] of converted) files.set(part, encoder.encode(xml));
  files.set(styles, encoder.encode(addCoverStyles(removeChangeRecords(decoder.decode(files.get(styles)!)))));
  if (numbering && files.has(numbering)) files.set(numbering, encoder.encode(removeChangeRecords(decoder.decode(files.get(numbering)!))));

  return { docx: await zip(files), counts };
}
