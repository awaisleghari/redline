/**
 * Checks that go beyond plain text: formatting (check 8), the marking of
 * formatting changes, clause numbers, leftover tracked changes (check 4) and
 * the cover page (check 5). All work from the Checker's own readings.
 */
import { NS } from '../common/namespaces';
import { describeFormat, FORMAT, FORMAT_MASK, STANDARD_COLOURS, staticKindOf, type ChangeColours, type StaticKind } from './formatting';
import type { DocxPackage } from './package';
import type { CheckFailure } from './report';
import { CHAR, FORM_READING, isStructureMark, linkAt, STATIC_STYLE, type Para, type Story } from './stories';
import { attribute, child, descendants, is, type XmlElement } from './xml';

const W = NS.w;
/** The namespace of equations (Office Math). */
const MATH = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const FORMAT_BITS = FORMAT_MASK;
/** Strikethrough is how deleted and moved-from text is shown, so it is not compared on such text. */
const STRIKES = FORMAT.strike | FORMAT.doubleStrike;

function excerptAt(text: string, at: number): string {
  const start = Math.max(0, at - 30);
  const end = Math.min(text.length, at + 40);
  return `${start > 0 ? '…' : ''}${text.slice(start, end)}${end < text.length ? '…' : ''}`;
}

/**
 * Walk two readings that have identical text, paragraph by paragraph, handing
 * each pair of paragraphs to `visit`. Returns the first failure `visit`
 * reports. If the texts are not identical the readings cannot be lined up, and
 * that is itself reported (the text checks will have failed too).
 */
function alongside(
  expected: Story[],
  actual: Story[],
  expectedName: string,
  visit: (want: Para, got: Para, where: string) => CheckFailure | undefined,
): CheckFailure | undefined {
  const actualByKey = new Map(actual.map((s) => [s.key, s]));
  for (const want of expected) {
    const got = actualByKey.get(want.key);
    const sameShape = got && got.details.length === want.details.length && got.details.every((p, i) => p.text === want.details[i]!.text);
    if (!got || !sameShape) return { message: `This could not be checked because the text does not match the ${expectedName} (see the text checks).`, where: want.label };
    let paragraphNumber = 0;
    for (let i = 0; i < want.details.length; i++) {
      if (isStructureMark(want.details[i]!.text)) continue;
      paragraphNumber++;
      const failure = visit(want.details[i]!, got.details[i]!, `${want.label}, paragraph ${paragraphNumber}`);
      if (failure) return failure;
    }
  }
  if (actual.some((s) => !expected.some((e) => e.key === s.key))) {
    return { message: `This could not be checked because the text does not match the ${expectedName} (see the text checks).` };
  }
  return undefined;
}

/**
 * Check 8: the output's text, as it stands once changes are accepted, has the
 * modified document's bold, italic, underline, capitals and hidden-text
 * settings. In a static redline, inserted text is underlined by design, so its
 * underline is not compared.
 */
export function formattingFailure(modified: Story[], accepted: Story[], isStatic: boolean): CheckFailure | undefined {
  return alongside(modified, accepted, 'modified document', (want, got, where) => {
    for (let i = 0; i < want.text.length; i++) {
      const wantCode = want.meta.charCodeAt(i);
      const gotCode = got.meta.charCodeAt(i);
      const ignore = isStatic && gotCode & CHAR.changed ? FORMAT.underline : 0;
      const a = wantCode & FORMAT_BITS & ~ignore;
      const b = gotCode & FORMAT_BITS & ~ignore;
      if (a !== b) {
        return {
          message: 'Text does not have the formatting it has in the modified document.',
          where,
          expected: `"${excerptAt(want.text, i)}" should be ${describeFormat(a)} at the point shown`,
          found: describeFormat(b),
        };
      }
    }
    return undefined;
  });
}

/**
 * Formatting changes are marked exactly where formatting changed: in the
 * static redline, a kept character is shaded if and only if its bold, italic,
 * underline, capitals or hidden-text setting differs from the original
 * document's, or it links somewhere else than it did in the original (a link
 * added, taken off or re-pointed); deleted and inserted text is never shaded.
 *
 * This is also where the original's links are verified in a static redline. The file shows each kept word
 * once, in the link it has now, so the original's link on a shaded word cannot be read from it. What is
 * verified instead: every word the original links is either in that same link still, or shaded; no word is
 * shaded unless its formatting or its link really differs; and deleted text links where it did.
 */
export function formatMarksFailure(original: Story[], staticRejected: Story[], staticAccepted: Story[]): CheckFailure | undefined {
  const fromOriginal = alongside(original, staticRejected, 'original document', (want, got, where) => {
    for (let i = 0; i < want.text.length; i++) {
      const gotCode = got.meta.charCodeAt(i);
      const shaded = (gotCode & CHAR.shaded) !== 0;
      const isText = (gotCode & CHAR.isText) !== 0;
      const ignore = gotCode & CHAR.changed ? STRIKES : 0;
      const formatDiffers = (want.meta.charCodeAt(i) & FORMAT_BITS & ~ignore) !== (gotCode & FORMAT_BITS & ~ignore);
      const [linkedBefore, linkedNow] = [linkAt(want, i), linkAt(got, i)];
      const linkDiffers = linkedBefore !== linkedNow;
      const differs = formatDiffers || linkDiffers;
      const linkWas = `linked to${linkedBefore || ' nothing (no link)'}`;
      const linkIs = `linked to${linkedNow || ' nothing (no link)'}`;
      if (gotCode & CHAR.changed) {
        if (shaded) return { message: 'Deleted text is marked as a formatting change.', where, found: excerptAt(got.text, i) };
        if (linkDiffers) return { message: 'Deleted text does not link where it did in the original document.', where, expected: linkWas, found: `"${excerptAt(got.text, i)}" is ${linkIs}` };
        if (formatDiffers && isText) {
          return { message: 'Deleted text does not have the formatting it had in the original document.', where, expected: describeFormat(want.meta.charCodeAt(i) & FORMAT_BITS), found: `"${excerptAt(got.text, i)}" is ${describeFormat(gotCode & FORMAT_BITS)}` };
        }
        continue;
      }
      if (linkDiffers && !shaded) {
        return { message: 'Text whose link changed is not marked as a formatting change.', where, expected: `"${excerptAt(got.text, i)}" was ${linkWas} and is now ${linkIs}: it should be shaded`, found: 'not shaded' };
      }
      if (!isText) continue; // markers (tabs, objects) follow the text around them
      if (differs && !shaded) {
        return { message: 'Text whose formatting changed is not marked as a formatting change.', where, expected: `"${excerptAt(got.text, i)}" was ${describeFormat(want.meta.charCodeAt(i) & FORMAT_BITS)} and is now ${describeFormat(gotCode & FORMAT_BITS)}: it should be shaded`, found: 'not shaded' };
      }
      if (!differs && shaded) {
        return { message: 'Text is marked as a formatting change although its formatting did not change.', where, expected: 'not shaded', found: `"${excerptAt(got.text, i)}" is shaded` };
      }
    }
    return undefined;
  });
  if (fromOriginal) return fromOriginal;
  for (const story of staticAccepted) {
    let paragraphNumber = 0;
    for (const paragraph of story.details) {
      if (isStructureMark(paragraph.text)) continue;
      paragraphNumber++;
      for (let i = 0; i < paragraph.text.length; i++) {
        const code = paragraph.meta.charCodeAt(i);
        if (code & CHAR.changed && code & CHAR.shaded) {
          return { message: 'Inserted text is marked as a formatting change.', where: `${story.label}, paragraph ${paragraphNumber}`, found: excerptAt(paragraph.text, i) };
        }
      }
    }
  }
  return undefined;
}

/** Clause numbers: every paragraph carries the automatic number it has in the modified document. */
export function numberingFailure(modified: Story[], accepted: Story[]): CheckFailure | undefined {
  return alongside(modified, accepted, 'modified document', (want, got, where) =>
    want.number === got.number
      ? undefined
      : {
          message: 'A paragraph does not carry the number it has in the modified document.',
          where: `${where} ("${excerptAt(want.text, 0)}")`,
          expected: want.number === '' ? '(no number)' : want.number,
          found: got.number === '' ? '(no number)' : got.number,
        },
  );
}

/** Which paragraphs are numbered in the stored forms of text boxes that are not the form read: the same as in the modified document. */
export function otherFormsFailure(upload: string[], output: string[], side: 'modified' | 'original' = 'modified'): CheckFailure | undefined {
  // On the old side only the readings are compared: a removed paragraph in a static redline gives up its numbering by design.
  const of = (list: string[]): string[] => (side === 'original' ? list.filter((entry) => entry.startsWith(FORM_READING)) : list);
  const [want, got] = [of(upload), of(output)];
  if (want.length === got.length && want.every((form, i) => form === got[i])) return undefined;
  return {
    message: `A text box is stored in a second form (for older programs) whose numbered paragraphs or field instructions differ from the ${side} document.`,
    where: 'text boxes and drawings',
  };
}

/**
 * Old numbers: in a static redline, a removed paragraph that was numbered in
 * the original shows that old number, struck through, in front of it; nothing
 * else carries one.
 */
export function oldNumberFailure(original: Story[], staticRejected: Story[]): CheckFailure | undefined {
  // Old numbers are shown in the main text only (PLAN.md); elsewhere none may appear.
  const inBody = new Set<Para>(original.filter((s) => s.key === 'body').flatMap((s) => s.details));
  return alongside(original, staticRejected, 'original document', (want, got, where) => {
    // A removed clause must not also keep a live automatic number.
    if (got.removed && got.number !== '') {
      return { message: 'A removed clause still carries a live automatic number.', where: `${where} ("${excerptAt(want.text, 0)}")`, expected: '(no number)', found: got.number };
    }
    const expected = got.removed && want.number !== '' && inBody.has(want) ? `${want.number}\t` : '';
    if (got.oldNumber === expected) return undefined;
    return {
      message: expected === '' ? 'An old clause number is shown where there should be none.' : 'A removed clause does not show the number it had in the original document.',
      where: `${where} ("${excerptAt(want.text, 0)}")`,
      expected: expected === '' ? '(no old number)' : expected.trimEnd(),
      found: got.oldNumber === '' ? '(no old number)' : got.oldNumber.trimEnd(),
    };
  });
}

const TRACKED_ELEMENTS = new Set(['ins', 'del', 'moveFrom', 'moveTo', 'delText', 'delInstrText', 'cellIns', 'cellDel', 'cellMerge', 'numberingChange']);

/** Check 4: names of any tracked-change markup left in the package, with the part it is in. */
export function leftoverTrackedChanges(pkg: DocxPackage): string[] {
  const found: string[] = [];
  for (const partName of pkg.partNames) {
    if (!partName.endsWith('.xml') || partName === '[Content_Types].xml') continue;
    const root = pkg.xml(partName);
    if (root.ns !== W) continue;
    const names = new Set<string>();
    for (const node of descendants(root)) {
      if (node.ns !== W) continue;
      if (TRACKED_ELEMENTS.has(node.name) || /Change$/.test(node.name) || /^(move|customXml)\w*Range(Start|End)$/.test(node.name)) names.add(node.name);
    }
    for (const name of names) found.push(`"${partName}" still contains tracked-change markup (${name}).`);
  }
  return found;
}

export interface StaticCounts {
  insertions: number;
  deletions: number;
  moves: number;
  formattingChanges: number;
  /** Stretches of text marked as moved to here (must be present exactly when moves are). */
  moveDestinations: number;
  /** Present when moved-from text and moved-to text do not hold substantially the same words. */
  moveMismatch?: CheckFailure;
}

/** One piece of a static redline in reading order: a run with content, a paragraph mark, or a boundary between notes. */
interface StaticPiece {
  kind: StaticKind | 'unchanged' | 'boundary';
  /** The piece is a paragraph mark. */
  mark: boolean;
  /** The piece is a run that itself holds text which is not blank. */
  words: boolean;
  /** Shown text of this piece ('' for paragraph marks and boundaries). */
  text: string;
}

/** A paragraph as the rule for paragraph marks needs it: what its mark is formatted as, its own runs, the table rows it stands in. */
interface StaticParagraph {
  kind: StaticKind | 'unchanged';
  /** The paragraph's own runs with content (not those of a text box inside it). */
  runs: { kind: StaticKind | 'unchanged'; words: boolean }[];
  /** The table rows the paragraph stands in. */
  rows: StaticRow[];
  /** What the paragraph stands directly in: the body, a table cell, a content control. */
  parent: XmlElement;
}

/** What a table row holds: the kinds of everything in it, and whether any of it is words. */
interface StaticRow {
  kinds: Set<StaticKind | 'unchanged'>;
  words: boolean;
}

interface StaticPart {
  pieces: StaticPiece[];
  formattingChanges: number;
  /** The paragraphs of each text of the part (the part itself, each footnote, each text box), in reading order. */
  texts: StaticParagraph[][];
}

/**
 * A static redline's parts, each as its pieces in reading order with the change each is formatted as, and its
 * formatting changes (unbroken stretches of shaded runs within one paragraph; a paragraph break note is one by
 * itself, whatever stands before it). The cover page is left out.
 */
function staticPieces(pkg: DocxPackage, colours: ChangeColours): StaticPart[] {
  const parts: StaticPart[] = [];
  const isCover = (paragraph: XmlElement): boolean => {
    const pPr = child(paragraph, W, 'pPr');
    const style = pPr && child(pPr, W, 'pStyle');
    return !!style && (attribute(style, W, 'val') ?? '').startsWith(STATIC_STYLE.coverPrefix);
  };
  const shownText = (node: XmlElement): string => (node.preserveSpace ? node.text : node.text.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, ''));
  const styleOf = (rPr: XmlElement | undefined): string | undefined => {
    const runStyle = rPr && child(rPr, W, 'rStyle');
    return runStyle && attribute(runStyle, W, 'val');
  };

  for (const partName of pkg.partNames) {
    if (!partName.endsWith('.xml') || partName === '[Content_Types].xml') continue;
    const root = pkg.xml(partName);
    if (root.ns !== W || !['document', 'hdr', 'ftr', 'footnotes', 'endnotes', 'comments'].includes(root.name)) continue;

    const pieces: StaticPiece[] = [];
    let formattingChanges = 0;
    const texts: StaticParagraph[][] = [[]];
    const open: { text: StaticParagraph[]; paragraphs: StaticParagraph[]; rows: StaticRow[] } = { text: texts[0]!, paragraphs: [], rows: [] };
    const within = (inner: StaticParagraph[] | undefined, read: () => void): void => {
      const outer = open.text;
      if (inner) texts.push((open.text = inner));
      read();
      open.text = outer;
    };
    const walk = (element: XmlElement): void => {
      for (const node of element.children) {
        if (node.ns !== W) {
          // An equation is content that is no run: nothing here says whether it changed, so the paragraph and the
          // table rows it stands in are not known to be one change from end to end.
          if (node.ns === MATH && node.name === 'oMath') {
            open.paragraphs[open.paragraphs.length - 1]?.runs.push({ kind: 'unchanged', words: false });
            for (const row of open.rows) row.kinds.add('unchanged');
          }
          walk(node);
          continue;
        }
        if (node.name === 'p') {
          if (isCover(node)) continue;
          let shadedBefore = false;
          const runs = (parent: XmlElement): void => {
            for (const c of parent.children) {
              if (is(c, W, 'r')) {
                const rPr = child(c, W, 'rPr');
                if (!c.children.some((x) => x !== rPr)) continue;
                const shading = rPr && child(rPr, W, 'shd');
                const shaded = !!shading && attribute(shading, W, 'fill')?.toUpperCase() === STATIC_STYLE.shadeFill;
                const note = styleOf(rPr) === STATIC_STYLE.paragraphSign;
                if (note || (shaded && !shadedBefore)) formattingChanges++;
                shadedBefore = shaded && !note;
              } else if (c.ns === W && ['hyperlink', 'sdt', 'sdtContent', 'smartTag', 'fldSimple', 'customXml'].includes(c.name)) runs(c);
            }
          };
          runs(node);
          const paragraph: StaticParagraph = { kind: 'unchanged', runs: [], rows: [...open.rows], parent: element };
          open.paragraphs.push(paragraph);
          walk(node);
          open.paragraphs.pop();
          const pPr = child(node, W, 'pPr');
          paragraph.kind = staticKindOf(pPr && child(pPr, W, 'rPr'), colours) ?? 'unchanged';
          for (const row of paragraph.rows) row.kinds.add(paragraph.kind);
          open.text.push(paragraph);
          pieces.push({ kind: paragraph.kind, mark: true, words: false, text: '' });
        } else if (node.name === 'r') {
          const rPr = child(node, W, 'rPr');
          // The old number typed in front of a removed clause belongs to that clause's change; it is not counted on its own.
          if (styleOf(rPr) === STATIC_STYLE.oldNumber) continue;
          if (node.children.some((x) => x !== rPr)) {
            const words = node.children.some((x) => is(x, W, 't') && shownText(x).trim() !== '');
            const kind = staticKindOf(rPr, colours) ?? 'unchanged';
            const text = node.children
              .map((x) => (is(x, W, 't') ? shownText(x) : is(x, W, 'tab') || is(x, W, 'br') || is(x, W, 'cr') ? ' ' : ''))
              .join('');
            pieces.push({ kind, mark: false, words, text });
            open.paragraphs[open.paragraphs.length - 1]?.runs.push({ kind, words });
            for (const row of open.rows) {
              row.kinds.add(kind);
              if (words) row.words = true;
            }
          }
          walk(node);
        } else if (node.name === 'footnote' || node.name === 'endnote' || node.name === 'comment') {
          pieces.push({ kind: 'boundary', mark: false, words: false, text: '' });
          within([], () => walk(node));
          pieces.push({ kind: 'boundary', mark: false, words: false, text: '' });
        } else if (node.name === 'txbxContent') {
          within([], () => walk(node));
        } else if (node.name === 'tr') {
          open.rows.push({ kinds: new Set(), words: false });
          walk(node);
          open.rows.pop();
        } else if (node.name !== 'pPr' && node.name !== 'rPr') {
          walk(node);
        }
      }
    };
    walk(root);
    parts.push({ pieces, formattingChanges, texts });
  }
  return parts;
}

const moveWords = (text: string): string[] => text.normalize('NFKC').toLowerCase().replace(/ß/g, 'ss').match(/[\p{L}\p{N}]+/gu) ?? [];

function wordBag(stretches: string[][]): { bag: Map<string, number>; total: number } {
  const bag = new Map<string, number>();
  let total = 0;
  for (const words of stretches) {
    for (const word of words) {
      bag.set(word, (bag.get(word) ?? 0) + 1);
      total++;
    }
  }
  return { bag, total };
}

function stretchCoverage(stretch: string[], opposite: Map<string, number>): number {
  const remaining = new Map(opposite);
  let matched = 0;
  for (const word of stretch) {
    const left = remaining.get(word) ?? 0;
    if (left > 0) {
      remaining.set(word, left - 1);
      matched++;
    }
  }
  return matched / stretch.length;
}

/**
 * The Checker's own count of the changes in a static redline, read from the
 * formatting alone. Definition (PLAN.md): reading each part in order, a change
 * is an unbroken stretch of text and paragraph marks of one kind; a move is
 * counted once, at its origin; a formatting change is an unbroken stretch of
 * shaded runs within one paragraph. The cover page itself is not counted.
 */
export function countStaticChanges(pkg: DocxPackage, colours: ChangeColours = STANDARD_COLOURS): StaticCounts {
  const counts: Record<StaticKind, number> = { inserted: 0, deleted: 0, movedFrom: 0, movedTo: 0 };
  const movedText: Record<'movedFrom' | 'movedTo', string[]> = { movedFrom: [], movedTo: [] };
  let formattingChanges = 0;
  for (const part of staticPieces(pkg, colours)) {
    formattingChanges += part.formattingChanges;
    let previous: StaticPiece['kind'] = 'boundary';
    let openMove = '';
    const flushMove = (): void => {
      if (previous === 'movedFrom' || previous === 'movedTo') {
        movedText[previous].push(openMove);
        openMove = '';
      }
    };
    for (const { kind, mark, text } of part.pieces) {
      if (kind !== previous) {
        flushMove();
        if (kind !== 'unchanged' && kind !== 'boundary') counts[kind]++;
        previous = kind;
      }
      if (kind === 'movedFrom' || kind === 'movedTo') openMove += mark ? ' ' : text;
    }
    flushMove();
  }

  let moveMismatch: CheckFailure | undefined;
  if (counts.movedFrom > 0 && counts.movedTo > 0) {
    const fromStretches = movedText.movedFrom.map(moveWords).filter((w) => w.length > 0);
    const toStretches = movedText.movedTo.map(moveWords).filter((w) => w.length > 0);
    const from = wordBag(fromStretches);
    const to = wordBag(toStretches);
    if ((from.total === 0) !== (to.total === 0)) {
      moveMismatch = {
        message: 'Text marked as moved away does not match the text marked as moved to here.',
        expected: 'moved-from and moved-to text both hold matching words',
        found: `${from.total} moved-from word(s), ${to.total} moved-to word(s)`,
      };
    } else if (from.total > 0) {
      let overlap = 0;
      for (const [word, count] of from.bag) overlap += Math.min(count, to.bag.get(word) ?? 0);
      const dice = (2 * overlap) / (from.total + to.total);
      const orphan =
        fromStretches.some((s) => s.length >= 2 && stretchCoverage(s, to.bag) < 0.5) ||
        toStretches.some((s) => s.length >= 2 && stretchCoverage(s, from.bag) < 0.5);
      if (dice < 0.8 || orphan) {
        moveMismatch = {
          message: 'Text marked as moved away does not match the text marked as moved to here.',
          expected: 'moved-from and moved-to text hold substantially the same words',
          found: `${Math.round(dice * 100)}% word overlap across ${counts.movedFrom} moved-from and ${counts.movedTo} moved-to stretch(es)`,
        };
      }
    }
  }

  return {
    insertions: counts.inserted,
    deletions: counts.deleted,
    moves: counts.movedFrom,
    formattingChanges,
    moveDestinations: counts.movedTo,
    moveMismatch,
  };
}

/**
 * A paragraph mark is not printed. One that is formatted as a change is shown only by a whole paragraph that came
 * or went with it (PLAN.md, Stage 9 revised):
 *
 *  - its own paragraph is formatted as that change from end to end and holds words;
 *  - or its own paragraph is that change and holds no words, and stands between such paragraphs of words, with
 *    nothing but more such empty paragraphs between (an empty line inside an added block);
 *  - or the paragraph after it is that change from end to end, holds words, and has a mark of its own that is not
 *    formatted as that change;
 *  - or it stands in a table row everything in which is that change, and which holds words.
 *
 * For a paragraph of words, and for a row that holds words, "that change" takes in a move: a paragraph whose words
 * are partly moved away and partly deleted went from end to end, and one whose words are partly moved here and
 * partly inserted came from end to end. For an empty line and for the clause after a break it does not; and
 * "between", "follows" and "the next" mean paragraphs that stand directly one after another in the same table cell,
 * body or content control (third review: the rule had looked from the last line of one cell into the next cell).
 *
 * Any other mark formatted as a change (a clause divided in two or two joined, whether or not a word changed
 * beside the break; an empty line or a row with no words that came or went) would print nothing to show that the
 * break came or went, on paper or in the PDF: there the redline must say it with a note instead (stories.ts) and
 * leave the mark plain. A note is ordinary unchanged text at the end of its paragraph, so a paragraph that ends
 * in one is never "that change from end to end".
 */
export function unshownParagraphMarks(pkg: DocxPackage, colours: ChangeColours = STANDARD_COLOURS): string[] {
  // What went with a paragraph that went: text deleted and text moved away (a clause moved with a word of it
  // dropped on the way is gone from end to end all the same). Likewise what came: text inserted and text moved here.
  const with_ = (kind: StaticKind): readonly (StaticKind | 'unchanged')[] => (kind === 'inserted' || kind === 'movedTo' ? ['inserted', 'movedTo'] : ['deleted', 'movedFrom']);
  const whole = (paragraph: StaticParagraph | undefined, kind: StaticKind): paragraph is StaticParagraph => !!paragraph && paragraph.runs.every((run) => with_(kind).includes(run.kind));
  // For an empty line, and for a clause that follows the break, the one kind is asked for and nothing else: an empty
  // line set into a block that moved is new, and the green clauses around it would not show that.
  const exact = (paragraph: StaticParagraph | undefined, kind: StaticKind): paragraph is StaticParagraph => !!paragraph && paragraph.runs.every((run) => run.kind === kind);
  // Paragraphs that follow one another directly: neighbours in the text, in the same cell, body or content control.
  const beside = (one: StaticParagraph | undefined, other: StaticParagraph | undefined): boolean => !!one && !!other && one.parent === other.parent;
  const words = (paragraph: StaticParagraph): boolean => paragraph.runs.some((run) => run.words);
  for (const { texts } of staticPieces(pkg, colours)) {
    for (const text of texts) {
      for (const [at, own] of text.entries()) {
        const kind = own.kind;
        if (kind === 'unchanged') continue;
        if (own.rows.some((row) => row.words && [...row.kinds].every((held) => with_(kind).includes(held)))) continue;
        if (whole(own, kind) && words(own)) continue;
        if (exact(own, kind)) {
          const emptyLine = (paragraph: StaticParagraph | undefined): boolean => exact(paragraph, kind) && !words(paragraph) && paragraph.kind === kind;
          let before = at;
          while (beside(text[before - 1], text[before]) && emptyLine(text[before - 1])) before--;
          let after = at;
          while (beside(text[after], text[after + 1]) && emptyLine(text[after + 1])) after++;
          const first = beside(text[before - 1], text[before]) ? text[before - 1] : undefined;
          const last = beside(text[after], text[after + 1]) ? text[after + 1] : undefined;
          if (exact(first, kind) && words(first) && first.kind === kind && exact(last, kind) && words(last)) continue;
        }
        const next = beside(own, text[at + 1]) ? text[at + 1] : undefined;
        if (exact(next, kind) && words(next) && next.kind !== kind) continue;
        return ['A paragraph mark is marked as a change, and nothing printed shows that the paragraph break came or went: no whole paragraph of words came or went with it, and no note says so.'];
      }
    }
  }
  return [];
}

export interface CoverExpectation {
  originalName: string;
  modifiedName: string;
  comparedAt: string;
  /** Which uploads the Checker itself found tracked changes in. */
  trackedChangesIn?: 'original' | 'modified' | 'both';
  /** True when the Checker itself found that a document already uses blue double underline, so insertions must be shown in the alternative colour. */
  alternativeInsertionColour?: boolean;
  alternativeDeletionColour?: boolean;
}

/** The legend's line for inserted text: plain, or saying why insertions are not in the usual blue. */
export const DELETED_LEGEND = { standard: 'Deleted text', alternative: 'Deleted text (shown in dark orange, because this document itself contains red struck-through text)' } as const;
export const INSERTED_LEGEND = { standard: 'Inserted text', alternative: 'Inserted text (shown in magenta, because this document itself contains blue double-underlined text)' } as const;

/** The legend's line for the note that shows a paragraph break which came or went: shaded, as the note is. */
export const PARAGRAPH_SIGN_LEGEND = '¶ paragraph break or table row changed';

/** What the cover page must say when an upload came with tracked changes of its own (and must not say otherwise). */
export const ACCEPTED_NOTE_EXPECTED = {
  original: 'Note: the original contained tracked changes. It was compared as if they had all been accepted.',
  modified: 'Note: the modified document contained tracked changes. It was compared as if they had all been accepted.',
  both: 'Note: both documents contained tracked changes. They were compared as if those had all been accepted.',
} as const;

/** Check 5: the cover page says exactly what it should, with the Checker's own counts. */
export function coverPageFailure(cover: string[], coverLooks: string[], expectation: CoverExpectation, counts: StaticCounts): CheckFailure | undefined {
  // Text shown as moved away must have arrived somewhere, and the other way round.
  if ((counts.moves === 0) !== (counts.moveDestinations === 0)) {
    return {
      message: counts.moves > 0 ? 'Text is marked as moved from somewhere, but nothing is marked as moved to anywhere.' : 'Text is marked as moved to here, but nothing is marked as moved from anywhere.',
      expected: 'every move has an origin and a destination',
      found: `${counts.moves} moved-from, ${counts.moveDestinations} moved-to`,
    };
  }
  if (counts.moveMismatch) return counts.moveMismatch;
  const insertedLegend = expectation.alternativeInsertionColour ? INSERTED_LEGEND.alternative : INSERTED_LEGEND.standard;
  const deletedLegend = expectation.alternativeDeletionColour ? DELETED_LEGEND.alternative : DELETED_LEGEND.standard;
  const expected = [
    'Comparison of documents',
    `Original: ${expectation.originalName}`,
    `Modified: ${expectation.modifiedName}`,
    `Compared: ${expectation.comparedAt}`,
    ...(expectation.trackedChangesIn ? [ACCEPTED_NOTE_EXPECTED[expectation.trackedChangesIn]] : []),
    'Legend',
    insertedLegend,
    deletedLegend,
    'Text moved from here',
    'Text moved to here',
    'Text whose formatting changed',
    PARAGRAPH_SIGN_LEGEND,
    'Changes',
    `Insertions: ${counts.insertions}`,
    `Deletions: ${counts.deletions}`,
    `Moves: ${counts.moves}`,
    `Formatting changes: ${counts.formattingChanges}`,
    '', // the empty paragraph that ends the cover page's own section
  ];
  if (cover.length === 0) return { message: 'The static redline has no cover page.' };
  for (let i = 0; i < Math.max(expected.length, cover.length); i++) {
    if (expected[i] === cover[i]) continue;
    const isCount = /^(Insertions|Deletions|Moves|Formatting changes): /.test(expected[i] ?? '');
    return {
      message: isCount ? 'A count on the cover page does not match the changes actually in the redline.' : 'The cover page does not say what it should.',
      where: `cover page, line ${i + 1}`,
      expected: expected[i] ?? '(no further lines)',
      found: cover[i] ?? '(line missing)',
    };
  }
  // The legend must show each style as it really is, and no line may be hidden or dressed as a change.
  const looks = expected.map((line) =>
    line === insertedLegend ? 'inserted' : line === deletedLegend ? 'deleted' : line === 'Text moved from here' ? 'movedFrom' : line === 'Text moved to here' ? 'movedTo' : line === 'Text whose formatting changed' || line === PARAGRAPH_SIGN_LEGEND ? 'shaded' : line === '' ? '' : 'plain',
  );
  for (let i = 0; i < looks.length; i++) {
    if (looks[i] === coverLooks[i]) continue;
    return { message: 'A line of the cover page is not formatted as it should be (the legend must show each style exactly, and nothing may be hidden).', where: `cover page, line ${i + 1} ("${expected[i]}")`, expected: looks[i] || '(empty)', found: coverLooks[i] || '(empty)' };
  }
  return undefined;
}
