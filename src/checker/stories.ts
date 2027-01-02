/**
 * The Checker's own reading of a Word file's text.
 *
 * A "story" is one independent flow of text: the body, a header, a footer, a
 * footnote, an endnote, or the text boxes anchored in one of those. Each story
 * is a list of paragraphs, each paragraph a plain string.
 *
 * A file is read in one of two views:
 *   - 'accepted': as if every tracked change were accepted;
 *   - 'rejected': as if every tracked change were rejected.
 * This is the Checker's own accept-all / reject-all, written separately from
 * anything in the Producer.
 *
 * Only the way text is split into runs is normalised away. Every character
 * (spaces, punctuation, digits, tabs, line breaks) is kept.
 */
import { NS } from '../common/namespaces';
import { FORMAT, STANDARD_COLOURS, staticKindOf, Styles, type ChangeColours, type StaticKind } from './formatting';
import { Numbering } from './numbering';
import { DocxPackage } from './package';
import { attribute, child, descendants, is, type XmlElement } from './xml';

/**
 * 'accepted' and 'rejected' are the two documents a redline stands for. 'all'
 * reads a static redline exactly as it is printed: every visible character,
 * inserted and deleted alike, cover page included (used to check the PDF).
 */
export type View = 'accepted' | 'rejected' | 'all';

/**
 * How changes are expressed in the file being read:
 *   - 'tracked': as Word tracked changes (w:ins, w:del, ...);
 *   - 'static': as fixed formatting (the static redline's colours and strikes).
 */
export type Markup = 'tracked' | 'static';

/**
 * What is known about one character of a paragraph, packed into a character
 * code: the low eight bits are its visible formatting (see FORMAT); then:
 */
export const CHAR = {
  /** A real character of text (as opposed to a marker standing for a tab-like thing or an object). */
  isText: 256,
  /** Carries the static redline's "formatting changed" shading. */
  shaded: 512,
  /** Part of a change that this view keeps (inserted text when accepting, deleted text when rejecting). */
  changed: 1024,
  /** Which kind of change (static redline): multiply the index in STATIC_KINDS, plus one, by this. */
  kindUnit: 2048,
} as const;

/** The change kinds in the order their index is stored in a character code. */
export const STATIC_KINDS: readonly StaticKind[] = ['inserted', 'deleted', 'movedFrom', 'movedTo'];
/** The kind of change a character code records, if any. */
export const kindOfCode = (code: number): StaticKind | undefined => STATIC_KINDS[Math.floor(code / CHAR.kindUnit) - 1];

/** Optional legacy form-field definition carried on a `fldChar begin` (only populated in view='all'). */
export type FieldDef =
  | { kind: 'checkbox'; checked: boolean }
  | { kind: 'dropdown'; value: string };

/** One paragraph (or structure marker) of a story, with what the checks beyond plain text need. */
export interface Para {
  text: string;
  /** One code per character of `text` (see CHAR). Empty for structure markers. */
  meta: string;
  /** The automatic number this paragraph carries ('' if none). */
  number: string;
  /** In a static redline: the old clause number typed in front of a removed paragraph ('' if none). */
  oldNumber: string;
  /** True when this paragraph itself is removed by the changes (so it exists only in the rejected view). */
  removed: boolean;
  /** True when the paragraph is a list item (numbered or bulleted), whether or not its label could be worked out. */
  listed: boolean;
  /** The bullet character of a bulleted item ('' otherwise). */
  bullet: string;
  /** True when a tab in the paragraph may draw a leader (dots, a line): one of its tab stops has one. */
  leader?: boolean;
  /** In a static redline: the kind of change the paragraph's own mark shows (its number or bullet is printed the same way). */
  markKind?: StaticKind;
  /** The links in the paragraph: which characters of `text` each covers, and where it points. Absent when there are none. */
  links?: LinkSpan[];
  /** In a static redline: true when this paragraph belongs to the cover page rather than the document. */
  cover?: boolean;
  /** True when the paragraph mark's own resolved rPr carries w:vanish (hidden text). */
  markHidden?: boolean;
  /**
   * In a static redline: the places in `text` (each the index of the character that follows) where a paragraph
   * break that a note stands for is joined in this reading. Ordinary spaces at exactly such a place are not
   * compared with the upload (break-notes.ts). Absent when there are none.
   */
  joins?: number[];
  /** Only in `view === 'all'`: form-field definitions aligned with each `MARK.fieldBegin` in `text`. */
  fieldDefs?: (FieldDef | null)[];
}

/** One link within a paragraph: characters `start` (included) to `end` (not included) point to `target`. */
export interface LinkSpan {
  start: number;
  end: number;
  target: string;
}

/** Where character `at` of a paragraph links to ('' when it is not part of a link). */
export function linkAt(paragraph: Para, at: number): string {
  for (const span of paragraph.links ?? []) if (at >= span.start && at < span.end) return span.target;
  return '';
}

const marker = (text: string): Para => ({ text, meta: '', number: '', oldNumber: '', removed: false, listed: false, bullet: '' });

/** Style ids the static redline uses for its own additions. The Checker recognises them by name. */
export const STATIC_STYLE = { coverPrefix: 'RedlineCover', oldNumber: 'RedlineOldNumber', layoutNote: 'RedlineLayoutNote', paragraphSign: 'RedlineParagraphSign', shadeFill: 'FFF2CC' } as const;
/** The sign that opens the note a static redline prints at the end of a paragraph whose mark came or went (a paragraph mark is not itself printed). */
export const PARAGRAPH_SIGN = '¶';
/**
 * What such a note may say, and what it then claims of the paragraph mark after it. A change that consists of
 * paragraph marks alone is a change of layout (owner's decision, 2026-12-08): it is said in words, on the shading
 * of a formatting change, and the mark itself carries no formatting of a change. So the note is what says that
 * the mark came or went, and the text checks verify that claim: read with the note taken at its word, the
 * paragraphs of the original and of the modified document must come out exactly.
 */
export const BREAK_NOTE: Readonly<Record<string, StaticKind>> = {
  '¶ break added': 'inserted',
  '¶ break removed': 'deleted',
};

/**
 * The note of a whole table row that came or went and holds no words that would show it: it stands once, at the
 * end of the row's first cell, and claims that change of the last paragraph mark of every cell of the row (a cell
 * exists for as long as its last paragraph mark does, so those marks are the row). The text checks verify the claim.
 */
export const ROW_NOTE: Readonly<Record<string, StaticKind>> = {
  '¶ table row added': 'inserted',
  '¶ table row removed': 'deleted',
};

/**
 * In a static redline: a note of the redline's own, saying that the wording after it is unchanged and only its
 * layout changed (see layout-notes.ts). `at` is the place in the story's entries where the noted wording begins.
 * Either the next `count` paragraphs were a table in the original, or the table that follows was `count` paragraphs.
 */
export interface LayoutNote {
  at: number;
  was: 'table' | 'paragraphs';
  count: number;
}

export type StoryKind = 'body' | 'header' | 'footer' | 'footnote' | 'endnote' | 'text box';

export interface Story {
  /** Stable identity used to match a story across two files. */
  key: string;
  kind: StoryKind;
  /** Plain-English name for reports, e.g. "footnote 2" or "header (section 1)". */
  label: string;
  paragraphs: string[];
  /** The same entries as `paragraphs`, with per-character detail. */
  details: Para[];
  /** A header or footer the section does not name itself but carries over from the section before. */
  carriedOver?: boolean;
  /** In a static redline: the layout notes met in this story, in order. */
  layoutNotes?: LayoutNote[];
}

export interface StoryReading {
  stories: Story[];
  /** The colour in which a static redline shows insertions (only meaningful for a static redline's reading). */
  colours: ChangeColours;
  /** Every part of the package this reading took text from. */
  partsRead: Set<string>;
  /** Footnote / endnote ids that were reached through a reference, per notes part. */
  noteIdsRead: Map<string, Set<string>>;
  /** Things that prevented a complete reading (dangling references and the like). */
  problems: string[];
  /**
   * Where each hyperlink points, in reading order, with the text it covers.
   * Links whose text is entirely removed in this view are left out. (A changed
   * destination is tracked as the old link's text deleted and the new link's
   * text inserted, so each view has exactly its own document's links.)
   */
  links: string[];
  /** Handwriting (pen strokes) the document holds, in reading order: a fingerprint of each. */
  inks: string[];
  /**
   * Clause numbers in the stored forms of drawings and text boxes that are NOT the form read (Word stores a text
   * box twice; a program may show either). One entry per such form, in reading order.
   */
  otherForms: string[];
  /** Templates that legacy shapes in the document ask for and the document does not define: such a shape may not be drawn as intended. */
  missingShapeTypes: string[];
  /** The text of each table row marked to repeat at the top of every page the table runs onto. */
  repeatRows: string[];
  /** How the pages are set up: sections, their headers and footers, page numbering, note numbering. */
  layout: Layout;
  /** In a static redline: the text of each line of the cover page, in order. */
  cover: string[];
  /** For each cover line, how its text is formatted: 'plain', a change kind, 'shaded', with ':hidden' if it would not be shown. */
  coverLooks: string[];
}

/** Markers standing in for things that are not characters but must not vanish unnoticed. */
export type PageKind = 'default' | 'first' | 'even';

/** One section of the main text, as far as the printed page depends on it. */
export interface SectionLayout {
  /** How many entries of the main text's `details` belong to this section and those before it. */
  end: number;
  /** The section begins on a new page (anything but a "continuous" break). */
  newPage: boolean;
  /** Its first page has a header and footer of its own. */
  titlePage: boolean;
  /** The page number its first page is given, when it says. */
  start: number | undefined;
  /** The page-number format (Word's name for it: 'decimal', 'lowerRoman', ...). */
  format: string;
  /** The story key of each header and footer the section itself names. */
  header: Partial<Record<PageKind, string>>;
  footer: Partial<Record<PageKind, string>>;
}

export interface Layout {
  sections: SectionLayout[];
  /** Even pages have headers and footers of their own. */
  evenAndOdd: boolean;
  /** How footnotes and endnotes are numbered (Word's names). */
  noteFormat: { footnote: string; endnote: string };
}

export const MARK = {
  footnote: '⟦footnote⟧',
  endnote: '⟦endnote⟧',
  object: '⟦object⟧',
  pageBreak: '⟦page break⟧',
  columnBreak: '⟦column break⟧',
  fieldBegin: '⟦field⟧',
  fieldResult: '⟦field result⟧',
  fieldEnd: '⟦end of field⟧',
  /** Table structure, as entries of their own between the paragraphs. */
  table: '⟦table⟧',
  row: '⟦table row⟧',
  cell: '⟦table cell⟧',
  tableEnd: '⟦end of table⟧',
  /** Start of one text box, as an entry of its own in a text-box story. */
  textBox: '⟦text box⟧',
} as const;

const STRUCTURE_MARKS: ReadonlySet<string> = new Set([MARK.table, MARK.row, MARK.cell, MARK.tableEnd, MARK.textBox]);
/** Is this story entry a table-structure marker rather than a paragraph? */
export const isStructureMark = (entry: string): boolean => STRUCTURE_MARKS.has(entry);

/**
 * Namespaces whose elements may sit between a paragraph and its text: Word's
 * own, and those of drawings, shapes and text boxes. Text reached only through
 * an element of any other namespace may or may not be shown by Word (it drops
 * unknown elements it is told it may ignore), so it cannot be verified.
 */
const KNOWN_WRAPPER_NAMESPACES: ReadonlySet<string> = new Set([
  NS.w,
  NS.mc,
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  'http://schemas.openxmlformats.org/drawingml/2006/main',
  'http://schemas.openxmlformats.org/drawingml/2006/picture',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
  'http://schemas.openxmlformats.org/officeDocument/2006/math',
  'urn:schemas-microsoft-com:vml',
  'urn:schemas-microsoft-com:office:office',
  'urn:schemas-microsoft-com:office:word',
]);
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const V_NS = 'urn:schemas-microsoft-com:vml';
const INK_NS = 'http://www.w3.org/2003/InkML';

/** Does an element hold any document markup at all (text, a note reference, a tab, a field, an equation, a shape...)? */
/**
 * Whether an element could hold something a reader sees as text: Word's own markup, a piece of text in a
 * drawing or an equation, or a legacy text box. Drawing settings that hold no text (colours, line and fill
 * styles, such as the "hidden fill" and "hidden line" extensions Word writes on pictures) do not count.
 */
function holdsWordMarkup(element: XmlElement): boolean {
  return element.children.some(
    (c) => c.ns === W || ((c.ns === A_NS || c.ns === M_NS) && (c.name === 't' || c.name === 'fld')) || (c.ns === V_NS && (c.name === 'textbox' || c.name === 'textpath')) || holdsWordMarkup(c),
  );
}

/** A short, stable fingerprint of a file's bytes (FNV-1a, two passes), to tell whether a picture or embedded object changed. */
function fingerprint(bytes: Uint8Array): string {
  let a = 0x811c9dc5;
  let b = 0x01000193;
  for (let i = 0; i < bytes.length; i++) {
    a = Math.imul(a ^ bytes[i]!, 0x01000193) >>> 0;
    b = Math.imul(b ^ bytes[bytes.length - 1 - i]!, 0x811c9dc5) >>> 0;
  }
  return `${bytes.length}:${a.toString(16)}:${b.toString(16)}`;
}

function allText(element: XmlElement, into: string[]): void {
  if (element.text.trim() !== '') into.push(element.text);
  for (const c of element.children) allText(c, into);
}

/**
 * The text of a w:t or w:delText as Word shows it: outer whitespace is dropped unless the element, or
 * the nearest element around it that says anything on the matter, says to preserve it.
 */
function textOf(node: XmlElement): string {
  if (node.preserveSpace) return node.text;
  return node.text.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

const W = NS.w;
const w = (element: XmlElement, name: string): boolean => is(element, W, name);

/** Tracked-change wrappers and which view drops their content. */
function droppedIn(element: XmlElement, view: View): boolean {
  if (element.ns !== W) return false;
  if (element.name === 'ins' || element.name === 'moveTo') return view === 'rejected';
  if (element.name === 'del' || element.name === 'moveFrom') return view === 'accepted';
  return false;
}

/** Does a property element (w:rPr of a paragraph mark, w:trPr, w:tcPr) carry a change that removes its owner in this view? */
function removedIn(properties: XmlElement | undefined, view: View, inserted: string[], deleted: string[]): boolean {
  if (!properties) return false;
  const names = view === 'rejected' ? inserted : deleted;
  return properties.children.some((c) => c.ns === W && names.includes(c.name));
}

interface NoteRef {
  kind: 'footnote' | 'endnote';
  id: string;
}

interface Context {
  view: View;
  /** Paragraphs of the story being read. */
  paragraphs: Para[];
  /** Text of paragraphs whose marks were removed, waiting to join the next paragraph. */
  pending: string;
  /** Per-character codes for everything emitted since the last paragraph was closed (parallel to `pending` plus the text being read). */
  meta: string;
  /** Code applied to characters being emitted now (formatting of the current run, and whether it is part of a change). */
  code: number;
  /** Links met since the last paragraph was closed (positions are those of `meta`). */
  spans: LinkSpan[];
  /** Layout notes met (static redline). They may stand only directly in the main text, a header or a footer: `topLevel`. */
  layoutNotes: LayoutNote[];
  topLevel: boolean;
  /** Style of the paragraph being read. */
  paragraphStyle: string | undefined;
  /** Old clause number met in the paragraph being read (static redline). */
  oldNumber: string;
  /** Whether the last paragraph read had its mark removed in this view. */
  lastMarkRemoved: boolean;
  /** In a static redline: the last paragraph mark read is dropped in this view on the word of a note (a paragraph break note, or its row's note). */
  lastMarkNoted: boolean;
  /**
   * In a static redline, while a table cell is read: the paragraph that ends the cell, whether the cell is the
   * first of its row, and what the row's note (ROW_NOTE), if the row carries one, claims of that paragraph's mark.
   */
  cellEnd?: { paragraph: XmlElement; first: boolean; rowKind?: StaticKind };
  /** Where, in the text being assembled, a paragraph break that a note stands for has been joined (see Para.joins). */
  joins: number[];
  /** Form-field definitions aligned with MARK.fieldBegin (populated only when view === 'all'). */
  fieldDefs: (FieldDef | null)[];
  /** Paragraphs of text boxes met while reading this story. */
  textBoxes: Para[];
  notes: NoteRef[];
  /** Section properties met, in order (for headers and footers). */
  sections: XmlElement[];
  /** For each of `sections`: how many paragraphs had been read when it ended. */
  sectionEnds: number[];
  /** Things found that make the text impossible to verify. Shared by every nested context. */
  problems: string[];
  /** The package and the part being read, for following links to pictures, charts and the like. */
  source: Source;
}

interface Source {
  pkg: DocxPackage;
  part: string;
  partsRead: Set<string>;
  links: string[];
  inks: string[];
  otherForms: string[];
  /** Shape templates (legacy drawings) defined anywhere in the document, and those its shapes ask for. */
  shapeTypes: { defined: Set<string>; used: Set<string> };
  markup: Markup;
  styles: Styles;
  numbering: Numbering;
  repeatRows: string[];
  /** The colour in which a static redline shows insertions. */
  colours: ChangeColours;
  /**
   * The reading's own list of problems. A form of a drawing that is read only to compare it with the other form
   * keeps its problems to itself; what is wrong with one of the redline's own additions (an old clause number, a
   * paragraph break note) is reported here, whichever form it stands in: such a run reads as nothing, so words kept in
   * one would otherwise be seen by nobody (review finding, Stage 9).
   */
  rootProblems: string[];
  /** When true (viewer-check only), skip empty covered vMerge continuation cells so hidden numbered paragraphs do not advance counters. */
  skipCoveredVMerge?: boolean;
}

function newContext(view: View, problems: string[], source: Source): Context {
  return { view, paragraphs: [], pending: '', meta: '', code: 0, spans: [], layoutNotes: [], topLevel: false, paragraphStyle: undefined, oldNumber: '', lastMarkRemoved: false, lastMarkNoted: false, joins: [], fieldDefs: [], textBoxes: [], notes: [], sections: [], sectionEnds: [], problems, source };
}

/** Record text being emitted, with the current character code, and hand it back. */
function emit(context: Context, text: string, isText = false): string {
  if (text !== '') context.meta += String.fromCharCode(context.code | (isText ? CHAR.isText : 0)).repeat(text.length);
  return text;
}

/** Is a change of this kind dropped in this view? */
function staticDropped(kind: StaticKind | undefined, view: View): boolean {
  if (!kind || view === 'all') return false;
  return view === 'accepted' ? kind === 'deleted' || kind === 'movedFrom' : kind === 'inserted' || kind === 'movedTo';
}

/** Read a run: its formatting applies to everything it emits. */
function readRun(run: XmlElement, context: Context): string {
  const rPr = child(run, W, 'rPr');
  const { markup, styles } = context.source;
  let code = styles.formatOf(rPr, context.paragraphStyle) | (context.code & CHAR.changed);
  if (markup === 'static') {
    const kind = staticKindOf(rPr, context.source.colours);
    const styleElement = rPr && child(rPr, W, 'rStyle');
    if (styleElement && attribute(styleElement, W, 'val') === STATIC_STYLE.oldNumber && context.view !== 'all') {
      // The old number of a removed clause: shown struck through, and not part of either document's text.
      const { rootProblems } = context.source;
      const own = (message: string): void => {
        if (!rootProblems.includes(message)) rootProblems.push(message);
      };
      if (kind !== 'deleted' && kind !== 'movedFrom') own('An old clause number is not marked as deleted text.');
      if (styles.formatOf(rPr, context.paragraphStyle) & FORMAT.hidden) own('An old clause number is formatted as hidden text.');
      if (!styles.defines(STATIC_STYLE.oldNumber)) own("An old clause number uses a style that the document's style sheet does not define.");
      const saved = context.meta;
      const label = inlineText(run, context);
      context.meta = saved;
      if (context.view === 'rejected') context.oldNumber += label;
      return '';
    }
    if (styleElement && attribute(styleElement, W, 'val') === STATIC_STYLE.paragraphSign && context.view !== 'all') {
      // The note of a paragraph mark that came or went: the redline's own addition, and not part of either
      // document's text. It may hold one of its wordings and nothing else (or it would be a place to keep words out
      // of the comparison); where it may stand, and how it must look, is verified with its paragraph (breakNoteProblems).
      const content = run.children.filter((c) => !w(c, 'rPr'));
      if (content.length !== 1 || !w(content[0]!, 't') || content[0]!.children.length > 0 || !(Object.hasOwn(BREAK_NOTE, textOf(content[0]!)) || Object.hasOwn(ROW_NOTE, textOf(content[0]!)))) {
        const problem = 'A paragraph break note holds something other than what such a note says.';
        if (!context.source.rootProblems.includes(problem)) context.source.rootProblems.push(problem);
      }
      return '';
    }
    if (staticDropped(kind, context.view)) {
      // Everything inside a dropped run (a text box, say) must be marked the same way, or a reader would see it as ordinary text.
      const inner = (element: XmlElement): void => {
        for (const c of element.children) {
          if (w(c, 'r') && c.children.some((x) => !w(x, 'rPr')) && staticKindOf(child(c, W, 'rPr'), context.source.colours) !== kind) {
            context.problems.push('Text inside a deleted or inserted object is not itself marked as deleted or inserted.');
          }
          inner(c);
        }
      };
      inner(run);
      return '';
    }
    if (kind) code |= CHAR.changed | ((STATIC_KINDS.indexOf(kind) + 1) * CHAR.kindUnit);
    const shading = rPr && child(rPr, W, 'shd');
    if (shading && attribute(shading, W, 'fill')?.toUpperCase() === STATIC_STYLE.shadeFill) code |= CHAR.shaded;
  }
  const outer = context.code;
  context.code = code;
  const text = inlineText(run, context);
  context.code = outer;
  return text;
}

/**
 * What an element links to through a relationship (r:id, r:embed, ...): a
 * chart or diagram (its text is read), a picture or embedded file (its bytes
 * are fingerprinted), or an external address. Read at the place the document
 * anchors it, so a swapped chart or picture shows up as a difference there.
 */
function linkedContent(node: XmlElement, context: Context): string {
  let text = '';
  for (const [key, id] of node.attributes) {
    if (!key.startsWith(`${NS.r}|`) || id === '') continue;
    const { pkg, part, partsRead } = context.source;
    const rel = pkg.relationships(part).find((r) => r.id === id);
    if (!rel) continue; // a dangling id is reported by the structure check
    if (rel.external) {
      text += `⟦link to ${rel.target}⟧`;
      continue;
    }
    if (!rel.partName || !pkg.has(rel.partName)) continue;
    if (/\.xml$/i.test(rel.partName)) {
      const root = pkg.xml(rel.partName);
      if (root.ns === W) continue; // headers, footers and notes are read as stories of their own
      if (root.ns === INK_NS) {
        // Handwriting: pen strokes, stored as coordinates. There is no text in it. The strokes are noted, to be
        // compared between the files; the picture of them that the file carries alongside is read as a picture
        // (see alternateContentBranch).
        partsRead.add(rel.partName);
        context.source.inks.push(fingerprint(pkg.get(rel.partName)!));
        continue;
      }
      partsRead.add(rel.partName);
      const texts: string[] = [];
      allText(root, texts);
      text += `⟦linked content: ${texts.join(' | ')}⟧`;
    } else {
      partsRead.add(rel.partName);
      text += `⟦file ${fingerprint(pkg.get(rel.partName)!)}⟧`;
    }
  }
  return text;
}

/** Fold a nested reading (a cell, a text box) back into the one that contains it. */
function absorb(outer: Context, inner: Context): void {
  outer.notes.push(...inner.notes);
  for (const section of inner.sections) {
    outer.sections.push(section);
    outer.sectionEnds.push(outer.paragraphs.length);
  }
}

/** A field with nothing nested in it: its instruction, the words it shows (captured), and its end. */
/** Marks an entry of `otherForms` that is a form's full reading (the others record which paragraphs are numbered). */
export const FORM_READING = 'reading:';
const SIMPLE_FIELD = new RegExp(`${MARK.fieldBegin}[^⟦]*${MARK.fieldResult}([^⟦]*)${MARK.fieldEnd}`, 'g');

/**
 * mc:AlternateContent offers the same content in two forms (modern and
 * legacy), and which one is shown depends on the program opening the file.
 * Read the first, and insist that the other says exactly the same, so the text
 * is the same whichever is shown.
 */
function alternateContentBranch(element: XmlElement, context: Context, read: (branch: XmlElement, into: Context) => string): XmlElement | undefined {
  const branches = element.children.filter((c) => c.ns === NS.mc && (c.name === 'Choice' || c.name === 'Fallback'));
  const formNumbers: string[] = [];
  const formReadings: string[] = [];
  /** True when the forms show the same words and differ only in field instructions. */
  let instructionsDiffer = false;
  if (branches.length > 1) {
    // Every branch (there may be several Choices) must read the same: text, text boxes and note references.
    const readings = branches.map((branch) => {
      const probe = newContext(context.view, [], { ...context.source, partsRead: new Set(), links: [], inks: [], repeatRows: [] });
      // (These readings only compare the forms; they must not use up clause numbers.)
      const inline = context.source.numbering.withoutCounting(() => read(branch, probe));
      // Pictures are stored differently in the modern and legacy forms, so linked files are left out of this comparison.
      const texts = (list: Para[]): string[] => list.map((entry) => entry.text);
      // Clause numbers, form by form, each read from the same starting count. A published document's two forms
      // need not agree on them (found on a real contract: the legacy form on a different list), so they are not
      // compared with each other; the forms that are not read are recorded, and must be the same in the output
      // as in the modified document. Otherwise a program showing the other form would print numbers nothing
      // has checked (review finding).
      // What is recorded is which paragraphs are in a list, not the label each prints: the label of a form Word
      // never shows depends on list definitions that a published file may leave dangling and the engine rebuilds
      // (found on a real contract: no label could be worked out in the upload, "1." in the output).
      const numbers = (list: Para[]): string[] => list.map((entry) => (entry.listed ? 'listed' : ''));
      // A text box holding nothing but empty paragraphs shows no text: a drawing saved as shapes with such a box
      // and, for older programs, as a flat picture of itself reads the same either way.
      const shown = (list: Para[]): string[] => {
        const boxes: string[][] = [];
        for (const text of texts(list)) {
          if (text === '⟦text box⟧' || boxes.length === 0) boxes.push([]);
          if (text !== '⟦text box⟧') boxes[boxes.length - 1]!.push(text);
        }
        return boxes.filter((box) => box.some((text) => text.trim() !== '')).flatMap((box) => ['⟦text box⟧', ...box]);
      };
      const boxNumbers = numbers(probe.textBoxes.filter((entry) => entry.text.trim() !== '' && entry.text !== '⟦text box⟧'));
      // (Only what is numbered is of interest: a form with no numbered paragraph in this view records nothing, so
      // a box shown removed, or a drawing with no list in it, leaves no trace.)
      const numbered = [...numbers(probe.paragraphs), ...boxNumbers].filter((_entry, _index, all) => all.some((e) => e !== ''));
      formNumbers.push(numbered.length > 0 ? JSON.stringify(numbered) : '');
      const reading = JSON.stringify([inline, texts(probe.paragraphs), probe.pending, shown(probe.textBoxes), probe.notes]).replace(/⟦file [^⟧]*⟧/g, '');
      formReadings.push(reading);
      // What a reader sees is compared: the words a field shows, not the instruction behind it. (Found on a real
      // contract: a web address typed as plain text in one form and as a link showing the same words in the
      // other.) The instructions are not dropped: where the forms differ in them, the forms that are not read
      // are recorded in full, and must be the same in the output as in the modified document.
      // (Only a whole, simple field is reduced to the words it shows; anything else stays as it is and is compared in full.)
      return reading.replace(SIMPLE_FIELD, '$1');
    });
    instructionsDiffer = new Set(readings).size === 1 && new Set(formReadings).size > 1;
    if (new Set(readings).size > 1) {
      context.problems.push('A drawing or text box is stored in alternative forms whose text differs, so what a reader would see cannot be verified.');
    }
  }
  // Handwriting (found on a real contract: a stray pen mark) is stored as pen strokes with, as the other form, a
  // picture of them. The strokes cannot be compared with anything, and a program that rewrites the file may keep
  // only the picture. So the picture is the form that is read: it is what is compared between the files.
  const fallback = branches.find((branch) => branch.name === 'Fallback');
  // The strokes are still noted: a file that keeps them must keep them unchanged (the Checker compares them).
  if (fallback && branches[0] !== fallback) {
    const strokes = inkIn(branches[0]!, context);
    if (strokes.length > 0) {
      context.source.inks.push(...strokes);
      context.source.otherForms.push(...formNumbers.filter((form, i) => form !== '' && branches[i] !== fallback));
      if (instructionsDiffer) context.source.otherForms.push(...formReadings.filter((_, i) => branches[i] !== fallback).map((r) => FORM_READING + r));
      return fallback;
    }
  }
  context.source.otherForms.push(...formNumbers.slice(1).filter((form) => form !== ''));
  if (instructionsDiffer) context.source.otherForms.push(...formReadings.slice(1).map((r) => FORM_READING + r));
  return branches[0];
}

/** The pen strokes anything in this element links to: a fingerprint of each such part. */
function inkIn(element: XmlElement, context: Context): string[] {
  const { pkg, part, partsRead } = context.source;
  const found: string[] = [];
  for (const [key, id] of element.attributes) {
    if (!key.startsWith(`${NS.r}|`) || id === '') continue;
    const rel = pkg.relationships(part).find((r) => r.id === id);
    if (rel && !rel.external && rel.partName && /\.xml$/i.test(rel.partName) && pkg.has(rel.partName) && pkg.xml(rel.partName).ns === INK_NS) {
      partsRead.add(rel.partName);
      found.push(fingerprint(pkg.get(rel.partName)!));
    }
  }
  for (const c of element.children) found.push(...inkIn(c, context));
  return found;
}

function unknownWrapperProblem(node: XmlElement, context: Context): void {
  if (!KNOWN_WRAPPER_NAMESPACES.has(node.ns) && holdsWordMarkup(node)) {
    context.problems.push(`Text sits inside an element this tool does not know (${node.name}), so whether Word shows it cannot be verified.`);
  }
}

/** Read the inline content of a paragraph (or of anything inside one) into text. */
function inlineText(element: XmlElement, context: Context): string {
  let text = '';
  for (const node of element.children) {
    if (droppedIn(node, context.view)) continue;
    if (node.ns === NS.mc && node.name === 'AlternateContent') {
      const branch = alternateContentBranch(node, context, inlineText);
      if (branch) text += inlineText(branch, context);
      continue;
    }
    // Text that is not Word text but is still shown: drawing text, equations, watermarks.
    if ((node.ns === A_NS || node.ns === M_NS) && node.name === 't') {
      text += emit(context, node.text, true);
      continue;
    }
    // A shape type is a template for shapes (a definition, like a style): it draws nothing itself, and a file may
    // carry the same definition more than once. Only an actual shape's text is shown.
    if (node.ns === V_NS && node.name === 'shapetype') {
      const id = attribute(node, '', 'id');
      if (id) context.source.shapeTypes.defined.add(id);
      continue;
    }
    // A legacy shape drawn from a template must still have its template (see missingShapeTypes).
    if (node.ns === V_NS) {
      const type = attribute(node, '', 'type');
      if (type?.startsWith('#')) context.source.shapeTypes.used.add(type.slice(1));
    }
    if (node.ns === V_NS && node.name === 'textpath') {
      text += emit(context, `⟦shape text: ${attribute(node, '', 'string') ?? ''}⟧`);
      continue;
    }
    unknownWrapperProblem(node, context);
    if (node.ns !== W) text += emit(context, linkedContent(node, context));
    if (node.ns === W) {
      switch (node.name) {
        case 'hyperlink': {
          // Where the link goes is part of what the document says.
          const anchor = attribute(node, W, 'anchor');
          const start = context.meta.length;
          const covered = inlineText(node, context);
          // A link whose text is entirely removed in this view is not there to be followed.
          if (covered !== '') {
            const target = `${anchor ? ` bookmark ${anchor}` : ''}${linkedContent(node, context) || (anchor ? '' : ' nothing')}`;
            context.source.links.push(`"${covered}" links to${target}`);
            if (context.meta.length > start) context.spans.push({ start, end: context.meta.length, target });
          }
          text += covered;
          continue;
        }
        case 'r':
          text += readRun(node, context);
          continue;
        case 'ins':
        case 'del':
        case 'moveFrom':
        case 'moveTo': {
          // A tracked change this view keeps: what is inside is part of a change.
          const outer = context.code;
          context.code |= CHAR.changed;
          text += inlineText(node, context);
          context.code = outer;
          continue;
        }
        case 'object':
          text += emit(context, MARK.object + linkedContent(node, context));
          text += inlineText(node, context);
          continue;
        case 't':
        case 'delText':
          text += emit(context, textOf(node), true);
          continue;
        case 'tab':
          text += emit(context, '\t');
          continue;
        case 'ptab':
          text += emit(context, '⟦alignment tab⟧');
          continue;
        case 'br': {
          const type = attribute(node, W, 'type');
          text += emit(context, type === 'page' ? MARK.pageBreak : type === 'column' ? MARK.columnBreak : '\n');
          continue;
        }
        case 'cr':
          text += emit(context, '\n');
          continue;
        case 'fldChar': {
          const type = attribute(node, W, 'fldCharType');
          if (type === 'begin' && context.view === 'all') {
            const ff = child(node, W, 'ffData');
            let def: FieldDef | null = null;
            if (ff) {
              const cb = child(ff, W, 'checkBox');
              const dd = child(ff, W, 'ddList');
              if (cb) {
                const chEl = child(cb, W, 'checked');
                const defEl = child(cb, W, 'default');
                const flagEl = chEl ?? defEl;
                const raw = flagEl ? (attribute(flagEl, W, 'val') ?? '1').toLowerCase() : '0';
                const checked = flagEl !== undefined && raw !== '0' && raw !== 'false' && raw !== 'off';
                def = { kind: 'checkbox', checked };
              } else if (dd) {
                const entries = dd.children.filter((c) => is(c, W, 'listEntry')).map((c) => attribute(c, W, 'val') ?? '');
                const resEl = child(dd, W, 'result') ?? child(dd, W, 'default');
                const idx = resEl ? Number(attribute(resEl, W, 'val') ?? 0) : 0;
                const chosen = Number.isInteger(idx) && idx >= 0 && idx < entries.length ? entries[idx]! : '';
                def = { kind: 'dropdown', value: chosen };
              }
            }
            context.fieldDefs.push(def);
          }
          text += emit(context, type === 'begin' ? MARK.fieldBegin : type === 'separate' ? MARK.fieldResult : type === 'end' ? MARK.fieldEnd : '');
          continue;
        }
        case 'instrText':
        case 'delInstrText':
          text += emit(context, node.text); // the field's code: compared, so a cross-reference cannot be silently repointed
          continue;
        case 'fldSimple':
          if (context.view === 'all') context.fieldDefs.push(null);
          text += emit(context, `${MARK.fieldBegin}${attribute(node, W, 'instr') ?? ''}${MARK.fieldResult}`);
          text += inlineText(node, context);
          text += emit(context, MARK.fieldEnd);
          continue;
        case 'altChunk':
        case 'subDoc':
          context.problems.push('The document pulls in content from another file (an embedded or linked sub-document), which cannot be checked.');
          continue;
        case 'noBreakHyphen':
          text += emit(context, '‑');
          continue;
        case 'softHyphen':
          text += emit(context, '­');
          continue;
        case 'sym':
          text += emit(context, `⟦symbol ${attribute(node, W, 'font') ?? ''} ${attribute(node, W, 'char') ?? ''}⟧`);
          continue;
        case 'footnoteReference':
          context.notes.push({ kind: 'footnote', id: attribute(node, W, 'id') ?? '' });
          text += emit(context, MARK.footnote);
          continue;
        case 'endnoteReference':
          context.notes.push({ kind: 'endnote', id: attribute(node, W, 'id') ?? '' });
          text += emit(context, MARK.endnote);
          continue;
        case 'drawing':
        case 'pict':
          // A legacy picture element holding nothing at all (found on real contracts: what the engine leaves behind
          // when it moves a template out), or nothing but shape types (templates for shapes, see below), draws
          // nothing: it is a place where definitions are kept. Found on real contracts: a program that rewrites the
          // file may gather a definition into such an element of its own, and a reader sees no difference.
          if (node.name === 'pict' && node.children.every((child) => child.ns === V_NS && child.name === 'shapetype')) {
            // What it defines is still noted: shapes elsewhere may be drawn from it (see missingShapeTypes).
            for (const definition of node.children) {
              const id = attribute(definition, '', 'id');
              if (id) context.source.shapeTypes.defined.add(id);
            }
            continue;
          }
          // The marker, then any text shown inside the object (watermark or shape text).
          // Text boxes inside it are read into the text-box story as they are met.
          text += emit(context, MARK.object);
          text += inlineText(node, context);
          continue;
        case 'txbxContent': {
          // A text box is its own flow of paragraphs, read into the text-box story.
          const box = newContext(context.view, context.problems, context.source);
          box.code = context.code & CHAR.changed;
          readBlocks(node, box);
          context.textBoxes.push(marker(MARK.textBox), ...box.paragraphs, ...box.textBoxes);
          absorb(context, box);
          continue;
        }
        case 'pPr':
        case 'rPr':
          continue; // properties are not document text
        default:
          break;
      }
    } else if (context.view === 'all' && node.ns === M_NS && node.name === 'd') {
      const dPr = child(node, M_NS, 'dPr');
      const dAttr = (tag: string): string | undefined => {
        const el = dPr && child(dPr, M_NS, tag);
        return el ? (attribute(el, M_NS, 'val') ?? [...el.attributes].find(([k]) => k === 'val')?.[1]) : undefined;
      };
      const begChr = dAttr('begChr') ?? '(';
      const endChr = dAttr('endChr') ?? ')';
      const sepChr = dAttr('sepChr') ?? '|';
      const args = node.children.filter((c) => c.ns === M_NS && c.name === 'e');
      if (begChr) text += emit(context, begChr, true);
      args.forEach((arg, idx) => {
        if (idx > 0 && sepChr) text += emit(context, sepChr, true);
        text += inlineText(arg, context);
      });
      if (endChr) text += emit(context, endChr, true);
      continue;
    }
    text += inlineText(node, context);
  }
  return text;
}

/** Close the paragraph being assembled and add it to the story. */
function closeParagraph(context: Context, number: string, removed: boolean, listed = false, bullet = '', markKind?: StaticKind): void {
  if (context.meta.length !== context.pending.length) throw new Error('internal error: character details are out of step with the text');
  const para: Para = { text: context.pending, meta: context.meta, number, oldNumber: context.oldNumber, removed, listed, bullet, markKind };
  if (context.spans.length > 0) para.links = context.spans;
  if (context.joins.length > 0) para.joins = context.joins;
  if (context.fieldDefs.some((d) => d !== null)) para.fieldDefs = context.fieldDefs;
  context.paragraphs.push(para);
  context.joins = [];
  context.fieldDefs = [];
  context.spans = [];
  context.pending = '';
  context.meta = '';
  context.oldNumber = '';
}

/**
 * The paragraph whose properties this paragraph's text has in this view. Paragraph properties belong to the
 * paragraph mark. When tracked changes remove a mark, the text before it joins the next paragraph and takes that
 * paragraph's properties (so text that joins a heading is formatted as the heading). `siblings` is the content of
 * the paragraph's container, and `index` the paragraph's place in it.
 */
const BETWEEN_PARAGRAPHS = /^(bookmarkStart|bookmarkEnd|proofErr|permStart|permEnd|commentRangeStart|commentRangeEnd|move(From|To)Range(Start|End))$/;

function survivingParagraph(paragraph: XmlElement, siblings: XmlElement[], index: number, context: Context): XmlElement {
  if (context.source.markup !== 'tracked' || context.view === 'all') return paragraph;
  const markRemoved = (p: XmlElement): boolean => {
    const properties = child(p, W, 'pPr');
    return removedIn(properties && child(properties, W, 'rPr'), context.view, ['ins', 'moveTo'], ['del', 'moveFrom']);
  };
  let current = paragraph;
  for (let i = index + 1; markRemoved(current); i++) {
    // Markers that hold no content (bookmarks and the like) do not keep paragraphs apart.
    while (siblings[i] && siblings[i]!.ns === W && BETWEEN_PARAGRAPHS.test(siblings[i]!.name)) i++;
    const next = siblings[i];
    // Only a paragraph directly after can be joined; anything else (a table, a wrapper, the end) ends the run of paragraphs.
    if (!next || !w(next, 'p')) return paragraph;
    current = next;
  }
  return current;
}

/** What a layout note may say, and what it then means. */
const LAYOUT_NOTE_WORDING: [RegExp, LayoutNote['was']][] = [
  [/^Layout changed: the next (paragraph) was previously in a table\.$/, 'table'],
  [/^Layout changed: the next ([1-9]\d*) paragraphs were previously in a table\.$/, 'table'],
  [/^Layout changed: the table below was previously a (single) paragraph\.$/, 'paragraphs'],
  [/^Layout changed: the table below was previously ([1-9]\d*) separate paragraphs\.$/, 'paragraphs'],
];

/**
 * A layout note in a static redline. It is the redline's own addition (like the cover page), so it is not part
 * of either document's text; it is recorded, and what it claims is verified against the original (layout-notes.ts).
 * It must look like what it is: shaded, visible, not dressed as a change, and worded exactly.
 */
function readLayoutNote(paragraph: XmlElement, context: Context): void {
  const { styles } = context.source;
  const problem = (text: string): void => void context.problems.push(text);
  if (!context.topLevel) problem('A layout note stands where none may (inside a table, a note or a text box).');
  if (context.pending !== '') problem('A layout note interrupts a paragraph.');
  if (!styles.defines(STATIC_STYLE.layoutNote)) problem("A layout note uses a style that the document's style sheet does not define.");
  const properties = child(paragraph, W, 'pPr');
  // The note's paragraph may state its style and nothing else: no section break (which would go unread here: review
  // finding), no numbering, no layout of its own.
  if (properties?.children.some((c) => !w(c, 'pStyle'))) problem('A layout note carries settings of its own (a section break, numbering or layout), which a note may not.');
  const numId = styles.numberingOf(properties) && child(styles.numberingOf(properties)!, W, 'numId');
  if (numId && attribute(numId, W, 'val') !== '0') problem('A layout note carries a clause number.');
  if (staticKindOf(properties && child(properties, W, 'rPr'), context.source.colours)) problem('A layout note is marked as a change.');
  let text = '';
  for (const run of paragraph.children) {
    if (run === properties) continue;
    const rPr = child(run, W, 'rPr');
    if (!w(run, 'r') || run.children.some((c) => c !== rPr && !w(c, 't'))) {
      problem('A layout note holds something other than its own words.');
      continue;
    }
    const shading = rPr && child(rPr, W, 'shd');
    if (!shading || attribute(shading, W, 'fill')?.toUpperCase() !== STATIC_STYLE.shadeFill) problem('A layout note is not shaded.');
    // Nothing but the shading: no colour or size of its own that could make the note unreadable (review finding).
    if (rPr?.children.some((c) => c !== shading)) problem('A layout note is formatted in a way of its own (colour, size or the like), which a note may not be.');
    if (staticKindOf(rPr, context.source.colours)) problem('A layout note is marked as a change.');
    if (styles.formatOf(rPr, STATIC_STYLE.layoutNote) & (FORMAT.hidden | FORMAT.strike | FORMAT.doubleStrike)) problem('A layout note is hidden or struck through.');
    text += run.children.filter((c) => w(c, 't')).map(textOf).join('');
  }
  for (const [wording, was] of LAYOUT_NOTE_WORDING) {
    const match = wording.exec(text);
    if (!match) continue;
    context.layoutNotes.push({ at: context.paragraphs.length, was, count: /^\d+$/.test(match[1]!) ? Number(match[1]) : 1 });
    return;
  }
  problem('A layout note does not say what it should.');
}

/** The smallest size, in half-points, at which a paragraph break note may be set: it is there to be read. */
const NOTE_MIN_SIZE = 14;
/** The least fixed height, in twentieths of a point, of a line in which a note can be read. */
const NOTE_MIN_ROOM = 200;

/** The runs of a paragraph, in reading order, that are its own: not those of a text box drawn inside it. */
function ownRuns(element: XmlElement, into: XmlElement[] = []): XmlElement[] {
  for (const c of element.children) {
    if (w(c, 'pPr') || w(c, 'txbxContent')) continue;
    if (w(c, 'r')) into.push(c);
    else ownRuns(c, into);
  }
  return into;
}

/**
 * The paragraph break note of a static redline (Stage 9, revised). Returns the change it claims of the paragraph
 * mark after it, when the paragraph carries one note that says what a note may say.
 *
 * The note claims that the mark came or went, so it may stand only where that is plain to a reader: directly at
 * the end of its paragraph, once, shaded as a change of formatting is, shown, in its own style and in no look of
 * its own; and at a mark that is not itself dressed as a change (the two would say the same thing twice, and be
 * counted twice). That a mark formatted as a change is shown by words is verified over the whole part
 * (unshownParagraphMarks, detail-checks.ts).
 */
function breakNoteOf(paragraph: XmlElement, formatKind: StaticKind | undefined, context: Context): StaticKind | undefined {
  const { styles, rootProblems } = context.source;
  const problem = (message: string): void => {
    if (!rootProblems.includes(message)) rootProblems.push(message);
  };
  const runs = ownRuns(paragraph);
  const propertiesOf = (run: XmlElement): XmlElement | undefined => child(run, W, 'rPr');
  const isNote = (run: XmlElement): boolean => {
    const style = propertiesOf(run) && child(propertiesOf(run)!, W, 'rStyle');
    return !!style && attribute(style, W, 'val') === STATIC_STYLE.paragraphSign;
  };
  const notes = runs.filter(isNote);
  if (notes.length === 0) return undefined;
  if (notes.length > 1) problem('A paragraph carries more than one paragraph break note.');
  const note = notes[notes.length - 1]!;
  const rPr = propertiesOf(note)!;
  if (formatKind) problem('A paragraph break note stands at a paragraph mark that is itself marked as a change.');
  if (!paragraph.children.includes(note)) problem('A paragraph break note stands inside a link or another wrapper, not at the end of its paragraph.');
  if (runs.slice(runs.indexOf(note) + 1).some((run) => run.children.some((c) => !w(c, 'rPr')))) problem('A paragraph break note is not the last thing in its paragraph.');
  const shading = child(rPr, W, 'shd');
  // (The shading is a plain fill: a pattern in a colour of its own could black the note out.)
  // Nor may a theme colour stand in for the fill.
  const plainFill =
    !!shading &&
    attribute(shading, W, 'fill')?.toUpperCase() === STATIC_STYLE.shadeFill &&
    attribute(shading, W, 'val') === 'clear' &&
    attribute(shading, W, 'color') === 'auto' &&
    shading.attributes.size === 3;
  if (!plainFill) problem('A paragraph break note is not shaded.');
  // Highlighting is the one thing a style may not speak of in Word's file format, so the note says for itself that
  // it has none: highlighting that reached it some other way could black it out.
  const highlight = child(rPr, W, 'highlight');
  if (!highlight || attribute(highlight, W, 'val') !== 'none' || highlight.attributes.size !== 1) problem('A paragraph break note does not say that it is not highlighted, so highlighting could black it out.');
  // Nothing but its style, that and the shading: no colour, size or strike of its own that could make it unreadable or dress it as a change.
  if (rPr.children.length !== 3 || rPr.children.some((c) => c !== shading && c !== highlight && !w(c, 'rStyle'))) problem('A paragraph break note is formatted in a way of its own (colour, size or the like), which a note may not be.');
  if (styles.formatOf(rPr, context.paragraphStyle) & (FORMAT.hidden | FORMAT.strike | FORMAT.doubleStrike)) problem('A paragraph break note is hidden or struck through.');
  if (!styles.defines(STATIC_STYLE.paragraphSign)) problem("A paragraph break note uses a style that the document's style sheet does not define.");
  // The size is the style's to state: left to the paragraph, a note in a spacer line set in 1 point could not be read.
  else if (!((styles.sizeStatedBy(STATIC_STYLE.paragraphSign) ?? 0) >= NOTE_MIN_SIZE)) problem('A paragraph break note is set too small to be read.');
  else if (!styles.definedUnambiguously(STATIC_STYLE.paragraphSign)) {
    problem('The style of a paragraph break note is defined twice, or shares its name with another style, so that a program could take the wrong one.');
  } else if (!statesPlainLook(styles.definitionOf(STATIC_STYLE.paragraphSign))) {
    problem('The style of a paragraph break note does not state a plain, readable look of its own, so the paragraph it stands in could make the note unreadable or dress it as a change.');
  }
  // A line of a fixed height too small for the note would cut it off.
  const paragraphProperties = child(paragraph, W, 'pPr');
  const lineSpacing = paragraphProperties && child(paragraphProperties, W, 'spacing');
  if (lineSpacing && attribute(lineSpacing, W, 'lineRule') === 'exact' && !(Number(attribute(lineSpacing, W, 'line')) >= NOTE_MIN_ROOM)) {
    problem('A paragraph break note stands in a line of a fixed height too small to show it.');
  }
  const content = note.children.filter((c) => !w(c, 'rPr'));
  if (notes.length !== 1 || content.length !== 1 || !w(content[0]!, 't')) return undefined;
  const says = textOf(content[0]!);
  if (Object.hasOwn(ROW_NOTE, says)) {
    // A row's note speaks for every cell of its row, so it has one place: the end of the row's first cell.
    if (context.cellEnd?.paragraph === paragraph && context.cellEnd.first) return ROW_NOTE[says];
    problem('A table row note stands somewhere other than at the end of the first cell of its row.');
    return undefined;
  }
  return BREAK_NOTE[says];
}

/** Fonts the note may be set in: ordinary fonts of letters. (A closed list: any other could be a font of signs.) */
const NOTE_FONTS = new Set(['arial', 'helvetica', 'liberation sans', 'calibri', 'verdana', 'tahoma', 'segoe ui', 'times new roman', 'liberation serif', 'cambria', 'georgia', 'courier new']);
/** The largest size, in half-points, a note may be set in: beyond it the note no longer reads as a note on the line. */
const NOTE_MAX_SIZE = 28;
const noteSize = (value: string): boolean => /^\d+$/.test(value) && Number(value) >= NOTE_MIN_SIZE && Number(value) <= NOTE_MAX_SIZE;

const isOff = (value: string | undefined): boolean => ['0', 'false', 'off'].includes(value ?? '');
/** What the definition of the note's style may hold besides its run properties. */
const NOTE_STYLE_PARTS = new Set(['name', 'semiHidden', 'uiPriority', 'unhideWhenUsed', 'rPr']);
/** Run properties the note's style must state, and state as off. */
const NOTE_LOOK_OFF = ['strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'vanish', 'webHidden', 'specVanish'];
/** Run properties the note's style may state either way: none of them makes a note unreadable. */
const NOTE_LOOK_FREE = new Set(['b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'noProof']);
/** Run properties the note's style must state, each with what its value must be. */
const NOTE_LOOK_VALUE: Record<string, (value: string) => boolean> = {
  // A dark colour: each of red, green and blue at a third of full strength at most.
  color: (value) => /^[0-9A-Fa-f]{6}$/.test(value) && [0, 2, 4].every((at) => parseInt(value.slice(at, at + 2), 16) <= 0x55),
  sz: noteSize,
  szCs: noteSize,
  u: (value) => value === 'none',
  effect: (value) => value === 'none',
  bdr: (value) => value === 'nil' || value === 'none',
  vertAlign: (value) => value === 'baseline',
  spacing: (value) => value === '0',
  position: (value) => value === '0',
  w: (value) => value === '100',
  em: (value) => value === 'none',
};

/**
 * Does the note's character style itself state a plain, readable look, and nothing else? A note carries nothing
 * but this style, "no highlight" and its shading, so whatever the style leaves unsaid comes from the paragraph the
 * note stands in: a heading set in a symbol font, white type, type squeezed to nothing. So the style is held to a
 * closed list. It is a character style based on no other; each property stands in it once; each is one of those
 * named above with the value asked for there (a font of letters named outright, a dark colour, no underline, strike,
 * border or effect, not hidden, squeezed, spread or raised; and, since Word's file format lets no style say whether
 * its text is right-to-left or complex-script type, a font of letters and a readable size for that case too); and
 * nothing else stands in it, of Word's own or of any extension (a second colour after the first, a fit-to-width, a
 * text fill of "none").
 */
function statesPlainLook(style: XmlElement | undefined): boolean {
  if (!style || attribute(style, W, 'type') !== 'character') return false;
  const once = (elements: XmlElement[]): boolean => new Set(elements.map((c) => c.name)).size === elements.length;
  if (style.children.some((c) => c.ns !== W || !NOTE_STYLE_PARTS.has(c.name)) || !once(style.children)) return false;
  const rPr = child(style, W, 'rPr');
  if (!rPr || rPr.children.some((c) => c.ns !== W) || !once(rPr.children)) return false;
  const stated = new Set<string>();
  for (const property of rPr.children) {
    const names = [...property.attributes.keys()];
    if (property.name === 'rFonts') {
      // Each font named outright (no theme font, no hint), and each of them a known font of letters.
      const slots = ['ascii', 'hAnsi', 'eastAsia', 'cs'].map((slot) => `${W}|${slot}`);
      if (names.some((name) => !slots.includes(name))) return false;
      if ([...property.attributes.values()].some((font) => !NOTE_FONTS.has(font.trim().toLowerCase()))) return false;
      if (!['ascii', 'hAnsi', 'cs'].every((slot) => attribute(property, W, slot) !== undefined)) return false;
    } else {
      if (names.some((name) => name !== `${W}|val`)) return false;
      const value = attribute(property, W, 'val');
      if (NOTE_LOOK_OFF.includes(property.name)) {
        if (!isOff(value)) return false;
      } else if (Object.hasOwn(NOTE_LOOK_VALUE, property.name)) {
        if (value === undefined || !NOTE_LOOK_VALUE[property.name]!(value)) return false;
      } else if (!NOTE_LOOK_FREE.has(property.name)) return false;
    }
    stated.add(property.name);
  }
  return ['rFonts', ...NOTE_LOOK_OFF, ...Object.keys(NOTE_LOOK_VALUE)].every((name) => stated.has(name));
}

/** What the note at the end of this paragraph says, when it is one note holding one piece of text (how it must look and stand is verified by breakNoteOf). */
function noteTextOf(paragraph: XmlElement): string | undefined {
  const notes = paragraph.children.filter((run) => {
    const rPr = w(run, 'r') ? child(run, W, 'rPr') : undefined;
    const style = rPr && child(rPr, W, 'rStyle');
    return !!style && attribute(style, W, 'val') === STATIC_STYLE.paragraphSign;
  });
  const content = notes.length === 1 ? notes[0]!.children.filter((c) => !w(c, 'rPr')) : [];
  return content.length === 1 && w(content[0]!, 't') ? textOf(content[0]!) : undefined;
}

/** The paragraph that ends a table cell: the last thing in it, looking into a content control that wraps it. */
function cellEndOf(cell: XmlElement): XmlElement | undefined {
  const blocks = cell.children.filter((c) => w(c, 'p') || w(c, 'tbl') || w(c, 'sdt'));
  const last = blocks[blocks.length - 1];
  if (!last) return undefined;
  if (w(last, 'p')) return last;
  const content = w(last, 'sdt') ? child(last, W, 'sdtContent') : undefined;
  return content ? cellEndOf(content) : undefined;
}

function readParagraph(paragraph: XmlElement, context: Context, siblings: XmlElement[] = [], index = 0): void {
  const properties = child(paragraph, W, 'pPr');
  const { markup, styles, numbering } = context.source;
  const ownStyle = properties && child(properties, W, 'pStyle');
  if (markup === 'static' && context.view !== 'all' && ownStyle && attribute(ownStyle, W, 'val') === STATIC_STYLE.layoutNote) {
    readLayoutNote(paragraph, context);
    return;
  }
  const survivingProperties = child(survivingParagraph(paragraph, siblings, index, context), W, 'pPr');
  const survivingStyle = survivingProperties && child(survivingProperties, W, 'pStyle');
  context.paragraphStyle = survivingStyle && attribute(survivingStyle, W, 'val');
  if (markup === 'static' && context.view !== 'all' && (context.paragraphStyle ?? '').startsWith(STATIC_STYLE.coverPrefix)) {
    context.problems.push('A paragraph inside the document carries the cover-page style, which would exempt it from the counts.');
  }
  const text = inlineText(paragraph, context);
  const markProperties = properties && child(properties, W, 'rPr');
  const markHidden = (styles.formatOf(markProperties, context.paragraphStyle) & FORMAT.hidden) !== 0;
  // In a static redline a paragraph mark that came or went says so by its formatting, or (where the change is of
  // paragraph marks alone) is left plain and has a note in words say so.
  const formatKind = markup !== 'static' ? undefined : staticKindOf(markProperties, context.source.colours);
  const ownNote = markup === 'static' && context.view !== 'all' ? breakNoteOf(paragraph, formatKind, context) : undefined;
  // The note of a table row speaks for the mark that ends each of the row's cells.
  const rowKind = markup === 'static' && context.view !== 'all' && context.cellEnd?.paragraph === paragraph ? context.cellEnd.rowKind : undefined;
  const noteKind = ownNote ?? rowKind;
  const markKind = formatKind ?? noteKind;
  context.paragraphStyle = undefined;

  const markRemoved =
    markup === 'static' ? staticDropped(markKind, context.view) : removedIn(markProperties, context.view, ['ins', 'moveTo'], ['del', 'moveFrom']);
  // Is the paragraph itself removed by the changes (whatever this view shows)?
  const removed = markup === 'static' ? markKind === 'deleted' || markKind === 'movedFrom' : removedIn(markProperties, 'accepted', [], ['del', 'moveFrom']);

  // Automatic numbering. In a static redline every paragraph in the file is
  // live and takes a number if it is numbered, so every paragraph is counted.
  // With tracked changes, a paragraph this view removes takes no number.
  const numPr = styles.numberingOf(properties);
  const number = markup === 'static' || !markRemoved ? numbering.next(numPr) : '';
  const numIdElement = numPr && child(numPr, W, 'numId');
  const listed = !!numIdElement && !['0', undefined].includes(attribute(numIdElement, W, 'val'));

  // In a static redline every line is printed, and a reader takes a paragraph's number (and whether it is a
  // removed clause) from the line the paragraph ends on. So a paragraph must end on a line that holds some of
  // its own text: otherwise the number would stand in front of text that is not the paragraph's (a removed
  // clause dressed as the one that stays: review finding). The Producer writes every run of paragraphs that way.
  if (markup === 'static' && context.view !== 'all' && !markRemoved && text === '' && context.pending !== '') {
    const problem = 'A paragraph ends on a line that holds none of its text, so its clause number or its mark would be printed on the wrong line.';
    if (!context.problems.includes(problem)) context.problems.push(problem);
  }
  context.pending += text;
  context.lastMarkRemoved = markRemoved;
  context.lastMarkNoted = markRemoved && !formatKind && !!noteKind;
  // A break that a note stands for, joined in this view: spaces at exactly this place are not compared (break-notes.ts).
  if (markRemoved && !formatKind && ownNote && !rowKind) context.joins.push(context.pending.length);
  if (markRemoved) return; // this paragraph joins the next one in this view
  closeParagraph(context, number, removed, listed, numbering.bulletOf(numPr), markKind);
  const closed = context.paragraphs[context.paragraphs.length - 1]!;
  if (markHidden) closed.markHidden = true;
  if (styles.hasLeaderTab(properties)) closed.leader = true;
  if (markup === 'static' && context.view === 'all' && ownStyle && (attribute(ownStyle, W, 'val') ?? '').startsWith(STATIC_STYLE.coverPrefix)) closed.cover = true;
  const section = properties && child(properties, W, 'sectPr');
  if (section) {
    context.sections.push(section);
    context.sectionEnds.push(context.paragraphs.length);
  }
}

/** Read block-level content (paragraphs, tables, containers) of a body, cell, note, header or text box. */
function readBlocks(container: XmlElement, context: Context): void {
  for (const [index, node] of container.children.entries()) {
    if (droppedIn(node, context.view)) continue;
    if (node.ns === NS.mc && node.name === 'AlternateContent') {
      // (As at a table and a content control: what stands in such a wrapper does not follow a noted break directly.)
      if (context.pending === '') context.joins = [];
      const branch = alternateContentBranch(node, context, (b, into) => {
        readBlocks(b, into);
        return '';
      });
      if (branch) readBlocks(branch, context);
      continue;
    }
    if (node.ns !== W) {
      if (holdsWordMarkup(node)) context.problems.push(`Text sits inside an element this tool does not know (${node.name}), so whether Word shows it cannot be verified.`);
      continue;
    }
    switch (node.name) {
      case 'altChunk':
      case 'subDoc':
        context.problems.push('The document pulls in content from another file (an embedded or linked sub-document), which cannot be checked.');
        break;
      case 'p':
        readParagraph(node, context, container.children, index);
        break;
      case 'tbl':
        flushPending(context);
        const tableStart = context.paragraphs.length;
        context.paragraphs.push(marker(MARK.table));
        if (context.source.skipCoveredVMerge) {
          const tableRows: XmlElement[] = [];
          const gatherRows = (holder: XmlElement): void => {
            const inner = w(holder, 'sdt') ? child(holder, W, 'sdtContent') : holder;
            if (!inner) return;
            for (const row of inner.children) {
              if (droppedIn(row, context.view)) continue;
              if (w(row, 'tr')) tableRows.push(row);
              else if (row.ns === W && (w(row, 'sdt') || w(row, 'customXml') || w(row, 'ins') || w(row, 'del') || w(row, 'moveFrom') || w(row, 'moveTo'))) gatherRows(row);
            }
          };
          gatherRows(node);
          const activeVMerge = new Map<string, boolean>();
          for (const row of tableRows) {
            const trPr = child(row, W, 'trPr');
            const gbEl = trPr && child(trPr, W, 'gridBefore');
            let col = gbEl ? Math.max(0, Number(attribute(gbEl, W, 'val')) || 0) : 0;
            const cells = collectRowCells(row);
            const skipCells = new Set<XmlElement>();
            const nextKeys = new Map<string, boolean>();
            for (const cell of cells) {
              const tcPr = child(cell, W, 'tcPr');
              const gsEl = tcPr && child(tcPr, W, 'gridSpan');
              const span = gsEl ? Math.max(1, Number(attribute(gsEl, W, 'val')) || 1) : 1;
              const vmEl = tcPr && child(tcPr, W, 'vMerge');
              const vmVal = vmEl ? (attribute(vmEl, W, 'val') ?? 'continue') : undefined;
              const key = `${col}:${span}`;
              if (vmVal === 'restart') {
                nextKeys.set(key, true);
              } else if (vmVal !== undefined && activeVMerge.get(key) && cellPlainText(cell).trim() === '') {
                skipCells.add(cell);
                nextKeys.set(key, true);
              }
              col += span;
            }
            activeVMerge.clear();
            for (const [k, v] of nextKeys) activeVMerge.set(k, v);
            readRow(row, context, skipCells);
          }
        } else {
          for (const row of node.children) {
            if (droppedIn(row, context.view)) continue;
            if (w(row, 'tr')) readRow(row, context);
            else if (w(row, 'sdt') || w(row, 'customXml') || w(row, 'ins') || w(row, 'del') || w(row, 'moveFrom') || w(row, 'moveTo')) readTableContainer(row, context);
          }
        }
        // A table none of whose rows exists in this view (wholly inserted or wholly deleted) is not there at all.
        if (!context.paragraphs.some((entry, index) => index > tableStart && entry.text === MARK.row && entry.meta === '')) context.paragraphs.length = tableStart;
        else context.paragraphs.push(marker(MARK.tableEnd));
        break;
      case 'sdt': {
        const content = child(node, W, 'sdtContent');
        // (As at a table: the paragraph that follows a noted break directly does not stand inside a content control.)
        if (context.pending === '') context.joins = [];
        if (content) readBlocks(content, context);
        break;
      }
      case 'customXml':
      case 'smartTag':
        // (As at a table and a content control: what stands in such a wrapper does not follow a noted break directly.)
        if (context.pending === '') context.joins = [];
        readBlocks(node, context);
        break;
      case 'ins':
      case 'del':
      case 'moveFrom':
      case 'moveTo': {
        const outer = context.code;
        context.code |= CHAR.changed;
        readBlocks(node, context);
        context.code = outer;
        break;
      }
      case 'sectPr':
        context.sections.push(node);
        context.sectionEnds.push(context.paragraphs.length);
        break;
      default: {
        // Nothing else that stands between paragraphs holds text (bookmarks, range markers). A run or the like put
        // there is not read as part of any paragraph, so it must not be let through unseen (review finding, Stage 9).
        const stray: string[] = [];
        allText(node, stray);
        const problem = 'Text stands directly between the paragraphs, outside any paragraph, so whether Word shows it cannot be verified.';
        if ((w(node, 'r') || stray.length > 0) && !context.problems.includes(problem)) context.problems.push(problem);
        break;
      }
    }
  }
  flushPending(context);
}

/** Text whose paragraph mark was removed with nothing after it to join: keep it, never lose it. */
function flushPending(context: Context): void {
  // Text that stands, in this view, before a paragraph mark the view drops, with nothing after the mark for it to
  // join (a table follows, or the cell or the text ends): the mark cannot have come or gone, whatever is said of
  // it. Said by the mark's formatting, that prints nothing. Said by a note, it is a false statement in words on
  // the page, and the comparison of the text would not see it: the text reads the same with the note or without.
  if (context.pending !== '' && context.lastMarkRemoved && context.lastMarkNoted) {
    const problem = 'A note says that a paragraph break or a table row came or went, at a place where the text beside it shows that it did not.';
    if (!context.source.rootProblems.includes(problem)) context.source.rootProblems.push(problem);
  }
  if (context.pending !== '' || context.oldNumber !== '') closeParagraph(context, '', true);
  // A noted break with no text of this view before it lets spaces pass at the start of the paragraph that follows
  // it directly, and of no other: not of one that stands after a table (review finding).
  context.joins = [];
}

function collectRowCells(row: XmlElement): XmlElement[] {
  const cells: XmlElement[] = [];
  const collect = (holder: XmlElement): void => {
    for (const cell of holder.children) {
      if (w(cell, 'tc')) cells.push(cell);
      else if (w(cell, 'sdt')) {
        const content = child(cell, W, 'sdtContent');
        if (content) collect(content);
      } else if (w(cell, 'customXml')) collect(cell);
    }
  };
  collect(row);
  return cells;
}

function cellPlainText(el: XmlElement): string {
  let out = '';
  for (const c of el.children) {
    if (w(c, 't') || w(c, 'delText')) out += c.text;
    else out += cellPlainText(c);
  }
  return out;
}

/** Rows wrapped in a content control or similar. */
function readTableContainer(wrapper: XmlElement, context: Context): void {
  const inner = w(wrapper, 'sdt') ? child(wrapper, W, 'sdtContent') : wrapper;
  if (!inner) return;
  for (const row of inner.children) {
    if (droppedIn(row, context.view)) continue;
    if (w(row, 'tr')) readRow(row, context);
    else if (row.ns === W) readTableContainer(row, context);
  }
}

function readRow(row: XmlElement, context: Context, skipCells?: Set<XmlElement>): void {
  if (context.source.markup === 'tracked' && removedIn(child(row, W, 'trPr'), context.view, ['ins'], ['del'])) return;
  // The row's cells: its own, and those that stand in a content control or a custom XML wrapper, at any depth.
  // (Third review: cells in a custom XML wrapper were not read, so nothing in them was compared.)
  const cells = collectRowCells(row);
  // Read the cells first: in a static redline a row is gone exactly when every one of its cells is gone.
  // In a static redline a row may say in its first cell that the whole row came or went (ROW_NOTE).
  const says = context.source.markup === 'static' && context.view !== 'all' && cells[0] && cellEndOf(cells[0]) ? noteTextOf(cellEndOf(cells[0])!) : undefined;
  const rowKind = says !== undefined && Object.hasOwn(ROW_NOTE, says) ? ROW_NOTE[says] : undefined;
  const kept = cells
    .map((cell, index) => (skipCells?.has(cell) ? undefined : readCell(cell, context, { first: index === 0, rowKind })))
    .filter((cell): cell is Context => cell !== undefined);
  // A row of a fixed height would cut off a note that does not fit it: one in a spacer row of 2 points, or one that a
  // narrow cell wraps onto a second line. So no note may stand in such a row, at any depth.
  if (context.source.markup === 'static') {
    const rowProperties = child(row, W, 'trPr');
    const height = rowProperties && child(rowProperties, W, 'trHeight');
    if (height && attribute(height, W, 'hRule') === 'exact') {
      const isNote = (run: XmlElement): boolean => {
        const rPr = w(run, 'r') ? child(run, W, 'rPr') : undefined;
        const style = rPr && child(rPr, W, 'rStyle');
        return !!style && attribute(style, W, 'val') === STATIC_STYLE.paragraphSign;
      };
      const problem = 'A paragraph break note stands in a table row of a fixed height, which could cut it off.';
      if ([...descendants(row)].some(isNote) && !context.source.rootProblems.includes(problem)) context.source.rootProblems.push(problem);
    }
  }
  // What a row's note says must be so: in the reading where the row is said to be absent, nothing of it remains.
  if (rowKind && staticDropped(rowKind, context.view) && kept.length > 0) {
    const problem = 'A note says that a table row came or went, and the row stands in both documents.';
    if (!context.source.rootProblems.includes(problem)) context.source.rootProblems.push(problem);
  }
  if (kept.length === 0 && context.source.markup === 'static' && cells.length > 0) return;
  context.paragraphs.push(marker(MARK.row));
  const rowProperties = child(row, W, 'trPr');
  if (rowProperties && child(rowProperties, W, 'tblHeader')) {
    // A heading row: Word prints it again at the top of each page the table continues onto.
    context.source.repeatRows.push(kept.flatMap((cell) => cell.paragraphs.map((p) => [...p.text].filter((_, i) => p.meta.charCodeAt(i) & CHAR.isText).join(''))).join(''));
  }
  for (const inner of kept) {
    context.paragraphs.push(marker(MARK.cell), ...inner.paragraphs);
    context.textBoxes.push(...inner.textBoxes);
    absorb(context, inner);
  }
}

/** Read one cell. Returns undefined when the cell does not exist in this view. */
function readCell(cell: XmlElement, context: Context, inRow: { first: boolean; rowKind?: StaticKind }): Context | undefined {
  if (context.source.markup === 'tracked' && removedIn(child(cell, W, 'tcPr'), context.view, ['cellIns'], ['cellDel'])) return undefined;
  // A cell is its own scope for joining paragraphs: text never leaks out of a cell.
  const inner = newContext(context.view, context.problems, context.source);
  inner.code = context.code & CHAR.changed;
  const end = cellEndOf(cell);
  if (end) inner.cellEnd = { paragraph: end, ...inRow };
  readBlocks(cell, inner);
  // In a static redline there are no flags on rows and cells: a cell is gone
  // in this view exactly when its last paragraph's mark is (Word never lets a
  // surviving cell lose its last paragraph mark) and nothing of it remains.
  if (context.source.markup === 'static' && inner.lastMarkRemoved && inner.paragraphs.length === 0) return undefined;
  // A cell that survives in this view always holds at least one paragraph, as it
  // does in Word. So a row or cell that should have vanished, but was left behind
  // empty, still shows up as a difference.
  if (inner.paragraphs.length === 0) inner.paragraphs.push(marker(''));
  return inner;
}

const isBlank = (paragraphs: Para[]): boolean => paragraphs.every((p) => p.text === '' || isStructureMark(p.text));
const storyOf = (key: string, kind: StoryKind, label: string, details: Para[]): Story => ({ key, kind, label, details, paragraphs: details.map((p) => p.text) });

/**
 * Read every story of a Word file in the given view.
 *
 * Stories with no text at all are left out, so "a header that exists but is
 * empty" and "no header" compare as equal.
 */
export function readStories(pkg: DocxPackage, view: View, markup: Markup = 'tracked', colours: ChangeColours = STANDARD_COLOURS, skipCoveredVMerge = false): StoryReading {
  const stories: Story[] = [];
  const partsRead = new Set<string>();
  const noteIdsRead = new Map<string, Set<string>>();
  const problems: string[] = [];
  const links: string[] = [];
  const inks: string[] = [];
  const otherForms: string[] = [];
  const shapeTypes = { defined: new Set<string>(), used: new Set<string>() };
  const cover: string[] = [];
  const coverLooks: string[] = [];
  const repeatRows: string[] = [];
  const layout: Layout = { sections: [], evenAndOdd: false, noteFormat: { footnote: 'decimal', endnote: 'lowerRoman' } };
  const add = (key: string, kind: StoryKind, label: string, details: Para[], layoutNotes: LayoutNote[] = []): void => {
    if (!isBlank(details)) stories.push(storyOf(key, kind, label, details));
    // (A note in a story with no text at all has nothing to stand over.)
    if (layoutNotes.length > 0 && isBlank(details)) problems.push('A layout note stands in a part of the document that holds no text.');
    if (layoutNotes.length > 0 && !isBlank(details)) stories[stories.length - 1]!.layoutNotes = layoutNotes;
  };

  const main = pkg.mainDocumentPart();
  let body = child(pkg.xml(main), W, 'body');
  if (!body) {
    problems.push('The main document has no body.');
    return { stories, partsRead, noteIdsRead, problems, links, inks, otherForms, missingShapeTypes: [...shapeTypes.used].filter((id) => !shapeTypes.defined.has(id)).sort(), cover, coverLooks, repeatRows, layout, colours };
  }
  partsRead.add(main);
  const shared = { pkg, partsRead, links, inks, otherForms, shapeTypes, markup, styles: new Styles(pkg, main), numbering: new Numbering(pkg, main), repeatRows, colours, rootProblems: problems, skipCoveredVMerge };

  if (markup === 'static' && view !== 'all') {
    // The cover page: the leading paragraphs in the cover styles. It is the
    // redline's own addition, so it is set aside here and verified separately.
    const isCover = (node: XmlElement): boolean => {
      const pPr = w(node, 'p') ? child(node, W, 'pPr') : undefined;
      const style = pPr && child(pPr, W, 'pStyle');
      return !!style && (attribute(style, W, 'val') ?? '').startsWith(STATIC_STYLE.coverPrefix);
    };
    let count = 0;
    while (count < body.children.length && isCover(body.children[count]!)) count++;
    const rawText = (element: XmlElement): string => (w(element, 't') ? element.text : element.children.map(rawText).join(''));
    for (const paragraph of body.children.slice(0, count)) {
      cover.push(rawText(paragraph));
      // How the line looks: the legend's samples must really be in each style, and nothing may be hidden.
      const pPr = child(paragraph, W, 'pPr');
      const styleElement = pPr && child(pPr, W, 'pStyle');
      // The cover's styles are the redline's own: they must be in the style sheet the document really uses,
      // or Word shows the cover page with none of its layout.
      const coverStyle = (styleElement && attribute(styleElement, W, 'val')) ?? '';
      const undefinedStyle = 'The cover page uses a style that the document\'s style sheet does not define.';
      if (!shared.styles.defines(coverStyle) && !problems.includes(undefinedStyle)) problems.push(undefinedStyle);
      const looks = new Set<string>();
      const look = (element: XmlElement): void => {
        for (const c of element.children) {
          if (w(c, 'r') && rawText(c) !== '') {
            const rPr = child(c, W, 'rPr');
            const shading = rPr && child(rPr, W, 'shd');
            const shaded = !!shading && attribute(shading, W, 'fill')?.toUpperCase() === STATIC_STYLE.shadeFill;
            const hidden = (shared.styles.formatOf(rPr, styleElement && attribute(styleElement, W, 'val')) & FORMAT.hidden) !== 0;
            looks.add(`${staticKindOf(rPr, colours) ?? (shaded ? 'shaded' : 'plain')}${hidden ? ':hidden' : ''}`);
          } else look(c);
        }
      };
      look(paragraph);
      coverLooks.push([...looks].sort().join(','));
    }
    if (body.children.slice(count).some((node) => isCover(node))) problems.push('A cover-page paragraph appears inside the document.');
    body = { ...body, children: body.children.slice(count) };
  }

  const bodyContext = newContext(view, problems, { ...shared, part: main });
  bodyContext.topLevel = true;
  readBlocks(body, bodyContext);
  // (The cover page's own section ended inside the paragraphs set aside above, so it is not in the list of sections.)
  add('body', 'body', 'main text', bodyContext.paragraphs, bodyContext.layoutNotes);
  add('body/text boxes', 'text box', 'text boxes in the main text', bodyContext.textBoxes);

  const notes: NoteRef[] = [...bodyContext.notes];

  // Headers and footers, through each section's references.
  const mainRels = pkg.relationships(main);
  /** The header or footer part in force for each kind and page type, as the sections go by. */
  const inForce = new Map<string, string>();
  bodyContext.sections.forEach((section, sectionIndex) => {
    const numbers = child(section, W, 'pgNumType');
    const start = Number(numbers ? (attribute(numbers, W, 'start') ?? NaN) : NaN);
    const breakType = child(section, W, 'type');
    const titlePage = child(section, W, 'titlePg');
    const sectionLayout: SectionLayout = {
      end: bodyContext.sectionEnds[sectionIndex] ?? bodyContext.paragraphs.length,
      newPage: (breakType && attribute(breakType, W, 'val')) !== 'continuous',
      titlePage: !!titlePage && !['0', 'false', 'off'].includes(attribute(titlePage, W, 'val') ?? '1'),
      start: Number.isInteger(start) ? start : undefined,
      format: (numbers && attribute(numbers, W, 'fmt')) ?? 'decimal',
      header: {},
      footer: {},
    };
    layout.sections.push(sectionLayout);
    // What this section names itself.
    const named = new Set<string>();
    for (const reference of section.children) {
      const kind = w(reference, 'headerReference') ? 'header' : w(reference, 'footerReference') ? 'footer' : undefined;
      if (!kind) continue;
      const type = attribute(reference, W, 'type') ?? 'default';
      const relId = attribute(reference, NS.r, 'id') ?? '';
      const label = `${kind} (section ${sectionIndex + 1}${type === 'default' ? '' : `, ${type} page`})`;
      const rel = mainRels.find((r) => r.id === relId);
      if (!rel?.partName || !pkg.has(rel.partName)) {
        problems.push(`The ${label} points to a part that does not exist.`);
        continue;
      }
      named.add(`${kind}/${type}`);
      inForce.set(`${kind}/${type}`, rel.partName);
      if (type === 'default' || type === 'first' || type === 'even') sectionLayout[kind][type] = `${kind}/${sectionIndex + 1}/${type}`;
    }
    // What the section shows: a header or footer it does not name is the one in force from the section
    // before ("same as previous"), so each section is read with the header and footer it really carries.
    // A file that names it again in every section and a file that leaves it to carry over then read alike.
    for (const [slot, partName] of inForce) {
      const [kind, type] = slot.split('/') as ['header' | 'footer', string];
      const label = `${kind} (section ${sectionIndex + 1}${type === 'default' ? '' : `, ${type} page`})`;
      const firstReading = !partsRead.has(partName);
      partsRead.add(partName);
      const context = newContext(view, problems, { ...shared, part: partName });
      context.topLevel = true;
      readBlocks(pkg.xml(partName), context);
      const key = `${kind}/${sectionIndex + 1}/${type}`;
      const before = stories.length;
      add(key, kind, label, context.paragraphs, context.layoutNotes);
      add(`${key}/text boxes`, 'text box', `text boxes in the ${label}`, context.textBoxes);
      if (!named.has(slot)) for (const story of stories.slice(before)) story.carriedOver = true;
      if (firstReading) notes.push(...context.notes);
    }
  });

  // Footnotes and endnotes, in the order the text refers to them. Matching by
  // order of reference (not by id) is deliberate: ids may be renumbered.
  for (const kind of ['footnote', 'endnote'] as const) {
    const partName = pkg.relationshipsOfType(main, `${kind}s`)[0]?.partName;
    const refs = notes.filter((n) => n.kind === kind);
    if (!partName || !pkg.has(partName)) {
      if (refs.length > 0) problems.push(`The text refers to ${kind}s but the file has no ${kind}s part.`);
      continue;
    }
    partsRead.add(partName);
    const byId = new Map<string, XmlElement>();
    const idsRead = noteIdsRead.get(partName) ?? new Set<string>();
    noteIdsRead.set(partName, idsRead);
    for (const note of pkg.xml(partName).children) {
      if (!w(note, kind)) continue;
      const id = attribute(note, W, 'id') ?? '';
      byId.set(id, note);
      // Separators and continuation notices are printed on the page too, so
      // they are read as stories of their own (normally they hold no text).
      const type = attribute(note, W, 'type');
      if (type && type !== 'normal') {
        idsRead.add(id);
        const context = newContext(view, problems, { ...shared, part: partName });
        readBlocks(note, context);
        add(`${kind} ${type}`, kind, `${kind} separator`, [...context.paragraphs, ...context.textBoxes]);
      }
    }
    refs.forEach((ref, index) => {
      const note = byId.get(ref.id);
      const label = `${kind} ${index + 1}`;
      if (!note) {
        problems.push(`A ${kind} reference (${label}) points to a ${kind} that does not exist.`);
        return;
      }
      idsRead.add(ref.id);
      const context = newContext(view, problems, { ...shared, part: partName });
      readBlocks(note, context);
      // A note always holds at least one paragraph, as a cell does: Word never lets a note lose its last paragraph
      // mark. (Found on a real contract: a draft whose emptied footnote had its one paragraph mark flagged as
      // removed. Read as no paragraph at all, it could never match the same note in the other files.)
      // (Only a note that does hold a paragraph: one with none at all is damaged, and must still show as different.)
      if (context.paragraphs.length === 0 && note.children.some((c) => w(c, 'p'))) context.paragraphs.push(marker(''));
      // Always keep the note's story, even if blank, so a missing note cannot hide.
      stories.push(storyOf(`${kind}/${index + 1}`, kind, label, context.paragraphs));
      add(`${kind}/${index + 1}/text boxes`, 'text box', `text boxes in ${label}`, context.textBoxes);
      if (context.notes.length > 0) problems.push(`A ${kind} contains a note reference, which this tool does not check.`);
    });
  }

  // Settings that change what a page prints.
  const settingsPart = pkg.relationshipsOfType(main, 'settings')[0]?.partName;
  if (settingsPart && pkg.has(settingsPart)) {
    const settings = pkg.xml(settingsPart);
    const flag = child(settings, W, 'evenAndOddHeaders');
    layout.evenAndOdd = !!flag && !['0', 'false', 'off'].includes(attribute(flag, W, 'val') ?? '1');
    for (const kind of ['footnote', 'endnote'] as const) {
      const properties = child(settings, W, `${kind}Pr`);
      const format = properties && child(properties, W, 'numFmt');
      if (format) layout.noteFormat[kind] = attribute(format, W, 'val') ?? layout.noteFormat[kind];
    }
  }
  // A section's own note numbering comes before the document's. Where the sections disagree, or the numbers
  // start again on each page or section, the Checker does not work the numbers out ('mixed' matches nothing).
  for (const kind of ['footnote', 'endnote'] as const) {
    const stated = new Set<string>();
    let restarts = false;
    for (const section of bodyContext.sections) {
      const properties = child(section, W, `${kind}Pr`);
      const format = properties && child(properties, W, 'numFmt');
      if (format) stated.add(attribute(format, W, 'val') ?? '');
      const restart = properties && child(properties, W, 'numRestart');
      if (restart && attribute(restart, W, 'val') !== 'continuous') restarts = true;
    }
    if (stated.size === 1) layout.noteFormat[kind] = [...stated][0]!;
    if (stated.size > 1 || restarts) layout.noteFormat[kind] = 'mixed';
  }

  return { stories, partsRead, noteIdsRead, problems, links, inks, otherForms, missingShapeTypes: [...shapeTypes.used].filter((id) => !shapeTypes.defined.has(id)).sort(), cover, coverLooks, repeatRows, layout, colours };
}
