/**
 * Producer: the copy of the static redline that is sent to the PDF converter.
 *
 * The converter (OnlyOffice's, or LibreOffice) is not Word. It lays a Word file out again with its own engine, and in
 * known ways it then prints something other than what the file holds:
 *
 *   - it works out cross-references again when it opens the file, and prints "Error: Reference source not found"
 *     where it cannot follow one, in place of the clause number stored in the file;
 *   - it cuts off whatever does not fit a table row of fixed height (as Word does on screen);
 *   - it lays a line flagged right-to-left out that way, though the line is in English or French;
 *   - it sets text in a much wider font where it does not have the font the document asks for.
 *
 * So the converter is given a copy in which neither can happen: every cross-reference is replaced
 * by the text stored for it, and a row of fixed height may grow to hold its text. The copy is never offered to
 * the user, and nothing here is trusted: the Checker compares the PDF with the static redline it has already
 * passed (not with this copy), so a mistake made here withholds the PDF like any other wrong PDF.
 */
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { NS } from '../common/namespaces';
import { unzip, zip } from '../common/zip';

const W = NS.w;
type El = Element;

/** Fields the converter must work out itself, page by page. */
const PAGE_FIELDS = /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i;
/**
 * The fields replaced by their stored text: cross-references. Others are left alone on purpose. A table of contents
 * in particular must stay a field: the converter prints its stored entries as they are, but once they are plain
 * paragraphs it hides their page numbers (which Word files mark "hidden in web view").
 */
const FROZEN_FIELDS = /^\s*(REF|NOTEREF|STYLEREF)\b/i;
const TEXT_PARTS = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;

const isW = (node: Node | null, name: string): node is El => !!node && node.nodeType === 1 && (node as El).namespaceURI === W && (node as El).localName === name;

interface Field {
  begin: El;
  separate?: El;
  end?: El;
  instruction: string;
  /** Holds another field, or is held by one, that must stay live. */
  keep: boolean;
  parent?: Field;
}

/** Replace fields written with begin / separate / end marks by their stored text. */
function freezeMarkedFields(root: El): void {
  const marks = root.getElementsByTagNameNS(W, '*');
  const fields: Field[] = [];
  const open: Field[] = [];
  /** For every element between a field's begin and its separate mark: the field. */
  const inInstruction: [El, Field][] = [];
  for (let i = 0; i < marks.length; i++) {
    const element = marks.item(i) as unknown as El;
    const current = open[open.length - 1];
    if (element.localName === 'fldChar') {
      const type = element.getAttributeNS(W, 'fldCharType');
      if (type === 'begin') {
        const field: Field = { begin: element, instruction: '', keep: false, parent: current };
        fields.push(field);
        open.push(field);
      } else if (type === 'separate' && current && !current.separate) current.separate = element;
      else if (type === 'end' && current) {
        current.end = element;
        open.pop();
      }
    } else if (current && !current.separate) {
      if (element.localName === 'instrText' || element.localName === 'delInstrText') current.instruction += element.textContent ?? '';
      if (element.localName === 'r') inInstruction.push([element, current]);
    }
  }
  if (open.length > 0) return; // a field left open: the part is left as it is
  for (const field of fields) {
    if (!PAGE_FIELDS.test(field.instruction)) continue;
    for (let f: Field | undefined = field; f; f = f.parent) f.keep = true;
  }
  // (A field held by one that stays live stays too.)
  const kept = (field: Field): boolean => field.keep || (!!field.parent && kept(field.parent));
  const frozen = new Set(fields.filter((field) => field.separate && field.end && FROZEN_FIELDS.test(field.instruction) && !kept(field)));
  if (frozen.size === 0) return;
  const drop = (mark: El): void => {
    const run = mark.parentNode as El;
    run.removeChild(mark);
    // A run left holding nothing but its settings goes too.
    let holds = false;
    for (let c = run.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && !isW(c, 'rPr')) holds = true;
    if (!holds && isW(run, 'r')) run.parentNode?.removeChild(run);
  };
  for (const [run, field] of inInstruction) {
    if (!frozen.has(field)) continue;
    // The instruction's runs: the instruction text goes; the begin mark is dropped below.
    for (const name of ['instrText', 'delInstrText']) {
      const texts = run.getElementsByTagNameNS(W, name);
      for (let i = texts.length - 1; i >= 0; i--) texts.item(i)!.parentNode!.removeChild(texts.item(i)!);
    }
    let holds = false;
    for (let c = run.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && !isW(c, 'rPr')) holds = true;
    if (!holds) run.parentNode?.removeChild(run);
  }
  for (const field of frozen) {
    if (field.begin.parentNode) drop(field.begin);
    if (field.separate!.parentNode) drop(field.separate!);
    if (field.end!.parentNode) drop(field.end!);
  }
}

/** Replace fields written as one element (fldSimple) by what they hold. */
function freezeSimpleFields(root: El): void {
  const found = root.getElementsByTagNameNS(W, 'fldSimple');
  const simple: El[] = [];
  for (let i = 0; i < found.length; i++) simple.push(found.item(i) as unknown as El);
  for (const field of simple) {
    if (!FROZEN_FIELDS.test(field.getAttributeNS(W, 'instr') ?? '')) continue;
    // (Not one that holds a live page field inside it.)
    const inner = field.getElementsByTagNameNS(W, 'fldSimple');
    let live = field.getElementsByTagNameNS(W, 'fldChar').length > 0;
    for (let i = 0; i < inner.length; i++) if (PAGE_FIELDS.test((inner.item(i) as unknown as El).getAttributeNS(W, 'instr') ?? '')) live = true;
    if (live) continue;
    const parent = field.parentNode!;
    while (field.firstChild) parent.insertBefore(field.firstChild, field);
    parent.removeChild(field);
  }
}

/**
 * No paragraph is laid out right to left. The product is for documents in English and French (owner's decision,
 * 2 December 2026). Some forms flag lines of English as right-to-left; a converter that obeys the flag prints the
 * closing bracket at the end of such a line as an opening bracket at its start.
 */
function dropRightToLeft(root: El): void {
  for (const name of ['bidi', 'rtl']) {
    const found = root.getElementsByTagNameNS(W, name);
    for (let i = found.length - 1; i >= 0; i--) {
      const flag = found.item(i) as unknown as El;
      // (Only the paragraph's and the run's own flag: a table's or a section's direction is another matter.)
      const parent = flag.parentNode as El | null;
      // (A flag that says "not right to left" is left as it is.)
      const off = ['0', 'false', 'off'].includes(flag.getAttributeNS(W, 'val') ?? '');
      if (parent && !off && (isW(parent, 'pPr') || isW(parent, 'rPr'))) parent.removeChild(flag);
    }
  }
}

/** A table row of fixed height may grow to hold its text. */
function letRowsGrow(root: El): void {
  const heights = root.getElementsByTagNameNS(W, 'trHeight');
  for (let i = 0; i < heights.length; i++) {
    const height = heights.item(i) as unknown as El;
    if (height.getAttributeNS(W, 'hRule') === 'exact') height.setAttributeNS(W, `${height.prefix ?? 'w'}:hRule`, 'atLeast');
  }
}

/**
 * Fonts the converter has, named for the fonts it has not (owner's decision, 2 December 2026: open fonts only, with
 * look-alikes named by us). Left to itself the converter replaces a font it lacks with whatever it judges nearest,
 * and for several common ones that is a much wider face: a form set in Lucida Bright came out at 66 pages for 39.
 * Each stand-in is an open font installed in the converter's image (pdf-container/Dockerfile) with measurements
 * close to the font it stands for. A font not listed here is left to the converter.
 */
const SERIF = 'Gelasio';
const SANS = 'Liberation Sans';
const MONO = 'Liberation Mono';
const STAND_INS: Record<string, string> = {
  // Metric twins.
  arial: SANS, helvetica: SANS, 'times new roman': 'Liberation Serif', times: 'Liberation Serif', 'courier new': MONO, courier: MONO,
  calibri: 'Carlito', cambria: 'Caladea', georgia: SERIF,
  // Serif faces of about Georgia's width.
  'lucida bright': SERIF, 'lucida fax': SERIF, 'goudy old style': SERIF, garamond: SERIF, 'book antiqua': SERIF, 'palatino linotype': SERIF, palatino: SERIF,
  century: SERIF, 'century schoolbook': SERIF, 'bookman old style': SERIF, constantia: SERIF, 'baskerville old face': SERIF, perpetua: SERIF, sylfaen: SERIF,
  // Sans-serif faces.
  'lucida sans': SANS, 'lucida sans unicode': SANS, 'lucida grande': SANS, verdana: SANS, tahoma: SANS, 'segoe ui': SANS, 'trebuchet ms': SANS,
  'century gothic': SANS, 'gill sans mt': SANS, 'gill sans': SANS, 'franklin gothic book': SANS, 'franklin gothic medium': SANS, candara: SANS, corbel: SANS,
  'microsoft sans serif': SANS, 'arial narrow': 'Liberation Sans Narrow', 'arial unicode ms': SANS, aptos: SANS,
  // Fixed width.
  consolas: MONO, 'lucida console': MONO, 'lucida sans typewriter': MONO,
};
const FONT_PARTS = /^word\/(document|header\d*|footer\d*|footnotes|endnotes|styles|numbering)\.xml$|^word\/theme\/[^/]+\.xml$/;
/** The font named in a run's settings (w:ascii and its kin) or in the theme (a:latin and its kin). */
const FONT_NAME = /(\b(?:w:ascii|w:hAnsi|w:cs|w:eastAsia)="|<a:(?:latin|ea|cs)\b[^>]*?\btypeface=")([^"]+)(")/g;

function nameFontsTheConverterHas(xml: string): string {
  return xml.replace(FONT_NAME, (whole, before: string, name: string, after: string) => {
    const standIn = STAND_INS[name.trim().toLowerCase()];
    return standIn ? `${before}${standIn}${after}` : whole;
  });
}

export async function makePrintCopy(staticRedline: Uint8Array): Promise<Uint8Array> {
  const files = await unzip(staticRedline);
  const decoder = new TextDecoder();
  const encoder = new TextEncoder();
  for (const [name, bytes] of files) {
    if (!FONT_PARTS.test(name)) continue;
    const before = decoder.decode(bytes);
    const after = nameFontsTheConverterHas(before);
    if (after !== before) files.set(name, encoder.encode(after));
  }
  for (const [name, bytes] of files) {
    if (!TEXT_PARTS.test(name)) continue;
    const xml = decoder.decode(bytes);
    if (!/fldChar|fldSimple|trHeight|<w:bidi|<w:rtl/.test(xml)) continue;
    const document = new DOMParser().parseFromString(xml, 'application/xml');
    const root = document.documentElement as unknown as El;
    freezeSimpleFields(root);
    freezeMarkedFields(root);
    letRowsGrow(root);
    dropRightToLeft(root);
    files.set(name, encoder.encode(new XMLSerializer().serializeToString(document)));
  }
  return zip(files);
}
