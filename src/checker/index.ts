/**
 * The Checker: an independent reviewer of every output.
 *
 * It is given the two uploads and one output, re-reads all three from their
 * raw bytes, and decides whether the user may have the output. It trusts
 * nothing the Producer says, and imports nothing from `src/producer/`.
 *
 * It fails closed: anything unexpected is a failed check, never a pass.
 */
import { compareStories } from './compare-text';
import { completenessFailure, coverageNote, unreadText } from './completeness';
import { NS } from '../common/namespaces';
import type { XmlElement } from './xml';
import { DELETED_COLOUR, FORMAT, INSERTED_COLOUR, Styles, usesDeletionLook, usesInsertionLook, type ChangeColours, type StaticKind } from './formatting';
import { DELETED_LEGEND, INSERTED_LEGEND, countStaticChanges, coverPageFailure, unshownParagraphMarks, formatMarksFailure, formattingFailure, leftoverTrackedChanges, numberingFailure, oldNumberFailure, otherFormsFailure } from './detail-checks';
import { alignLayoutNotes, type Aligned } from './layout-notes';
import { foldSpacesAtNotedBreaks } from './break-notes';
import { DocxPackage, isXmlPart, PackageError } from './package';
import { CHECK_TITLES, CHECKS_FOR, PDF_COMPLETE, type CheckFailure, type CheckId, type CheckReport, type CheckResult, type OutputKind } from './report';
import { CHAR, kindOfCode, readStories, type Story, type StoryReading } from './stories';
import { structureProblems } from './structure';

export type { CheckFailure, CheckId, CheckReport, CheckResult, OutputKind } from './report';
export type { StaticCounts } from './detail-checks';
export { CHECK_TITLES, CHECKS_FOR, OUTPUT_NAME, reportAsText } from './report';

export interface UploadCache {
  openOriginal(): Promise<DocxPackage>;
  openModified(): Promise<DocxPackage>;
  originalText?: StoryReading;
  modifiedText?: StoryReading;
  originalDeleted?: StoryReading[];
  modifiedDeleted?: StoryReading[];
  originalHadTracked?: boolean;
  modifiedHadTracked?: boolean;
}

/** Share parsed upload packages and readings across concurrent/consecutive checks of one comparison. */
export function createUploadCache(original: Uint8Array, modified: Uint8Array): UploadCache {
  let originalPkg: Promise<DocxPackage> | undefined;
  let modifiedPkg: Promise<DocxPackage> | undefined;
  return {
    openOriginal: () => (originalPkg ??= DocxPackage.open(original)),
    openModified: () => (modifiedPkg ??= DocxPackage.open(modified)),
  };
}

export interface CheckInput {
  /** The original upload, exactly as the user provided it. */
  original: Uint8Array;
  /** The modified upload, exactly as the user provided it. */
  modified: Uint8Array;
  /** The tracked-changes Word file to be checked. */
  output: Uint8Array;
  /** Optional shared cache for the uploads across checks of the same comparison. */
  uploads?: UploadCache;
}

const pass = (id: CheckId, note?: string): CheckResult => ({ id, title: CHECK_TITLES[id], passed: true, note });
const fail = (id: CheckId, failure: CheckFailure): CheckResult => ({ id, title: CHECK_TITLES[id], passed: false, failure });

function describe(error: unknown): string {
  if (error instanceof PackageError) return error.message;
  return `The check could not be completed (${error instanceof Error ? error.message : String(error)}).`;
}

/** Run a check; any exception is a failure of that check. */
function guarded(id: CheckId, run: () => CheckResult): CheckResult {
  try {
    return run();
  } catch (error) {
    return fail(id, { message: describe(error) });
  }
}

/** Hyperlinks must cover the same words and point to the same place as in the document being reproduced. */
/**
 * Handwriting. An output may hold the picture of a pen mark in place of the strokes (the picture is compared with
 * the text, as every picture is). But strokes it does hold must be the document's own, all of them and unchanged.
 */
function compareInks(expected: string[], found: string[], expectedName: string): CheckFailure | undefined {
  if (found.length === 0 || (expected.length === found.length && expected.every((ink, i) => ink === found[i]))) return undefined;
  return { message: `Handwriting (pen strokes) differs from the ${expectedName}.`, expected: `${expected.length} pen mark(s), unchanged`, found: `${found.length} pen mark(s), not the same` };
}

/** A legacy shape drawn from a template must find its template in the output wherever it did in the document being reproduced. */
function compareShapeTypes(expected: string[], found: string[], expectedName: string): CheckFailure | undefined {
  const lost = found.filter((id) => !expected.includes(id));
  if (lost.length === 0) return undefined;
  return { message: `A drawing has lost the template it is drawn from, which it has in the ${expectedName}, so it may not look the same.`, expected: 'every shape template present', found: `missing: ${lost.join(', ')}` };
}

function compareLinks(expected: string[], found: string[], expectedName: string): CheckFailure | undefined {
  for (let i = 0; i < Math.max(expected.length, found.length); i++) {
    if (expected[i] === found[i]) continue;
    return {
      message: `A hyperlink differs from the ${expectedName} (in the words it covers or in where it points).`,
      where: `hyperlink ${i + 1}`,
      expected: expected[i] ?? '(no further hyperlinks)',
      found: found[i] ?? '(no further hyperlinks)',
    };
  }
  return undefined;
}

interface Opened {
  original: DocxPackage;
  modified: DocxPackage;
  output: DocxPackage;
}

/** Open the three files, or produce the report that says they could not be opened. */
async function open(input: CheckInput, kind: OutputKind): Promise<Opened | CheckReport> {
  const failAll = (message: string): CheckReport => ({ output: kind, passed: false, checks: CHECKS_FOR[kind].map((id) => fail(id, { message })) });
  let original: DocxPackage;
  let modified: DocxPackage;
  try {
    original = await (input.uploads ? input.uploads.openOriginal() : DocxPackage.open(input.original));
    modified = await (input.uploads ? input.uploads.openModified() : DocxPackage.open(input.modified));
  } catch (error) {
    return failAll(`An uploaded file could not be read, so nothing could be checked. ${describe(error)}`);
  }
  try {
    return { original, modified, output: await DocxPackage.open(input.output) };
  } catch (error) {
    return failAll(describe(error));
  }
}

const finish = (kind: OutputKind, checks: CheckResult[]): CheckReport => ({ output: kind, passed: checks.length === CHECKS_FOR[kind].length && checks.every((c) => c.passed), checks });
const verdict = (id: CheckId, failure: CheckFailure | undefined, note?: string): CheckResult => (failure ? fail(id, failure) : pass(id, note));
const firstOf = (problems: string[]): CheckFailure | undefined => (problems.length > 0 ? { message: problems[0]! + (problems.length > 1 ? ` (and ${problems.length - 1} more)` : '') } : undefined);

/** Check a tracked-changes Word file (checks 1, 2, 6, 7 and 8 of PLAN.md, and clause numbers). */
export async function checkTrackedChanges(input: CheckInput): Promise<CheckReport> {
  const opened = await open(input, 'tracked-changes');
  if ('checks' in opened) return opened;
  const { original, modified, output } = opened;

  // Each reading is taken lazily and at most once; a reading that throws fails every check that needs it.
  const cache = new Map<string, StoryReading>();
  const reading = (name: string, make: () => StoryReading): StoryReading => {
    let value = cache.get(name);
    if (!value) cache.set(name, (value = make()));
    return value;
  };
  // Uploads are read as Word's own Compare reads them: any tracked changes already in them count as accepted.
  const originalText = (): StoryReading => reading('original', () => (input.uploads ? (input.uploads.originalText ??= readStories(original, 'accepted')) : readStories(original, 'accepted')));
  const modifiedText = (): StoryReading => reading('modified', () => (input.uploads ? (input.uploads.modifiedText ??= readStories(modified, 'accepted')) : readStories(modified, 'accepted')));
  const originalHad = (): boolean => (input.uploads ? (input.uploads.originalHadTracked ??= hadTrackedChanges(original)) : hadTrackedChanges(original));
  const modifiedHad = (): boolean => (input.uploads ? (input.uploads.modifiedHadTracked ??= hadTrackedChanges(modified)) : hadTrackedChanges(modified));
  const originalDeleted = (): StoryReading[] => (input.uploads ? (input.uploads.originalDeleted ??= deletedSide(original, originalHad())) : deletedSide(original, originalHad()));
  const modifiedDeleted = (): StoryReading[] => (input.uploads ? (input.uploads.modifiedDeleted ??= deletedSide(modified, modifiedHad())) : deletedSide(modified, modifiedHad()));
  const accepted = (): StoryReading => reading('accepted', () => readStories(output, 'accepted'));
  const rejected = (): StoryReading => reading('rejected', () => readStories(output, 'rejected'));

  const checks: CheckResult[] = [
    guarded('accept-all', () => {
      const failure = compareStories(modifiedText().stories, accepted().stories, 'modified document') ?? compareLinks(modifiedText().links, accepted().links, 'modified document') ?? compareInks(modifiedText().inks, accepted().inks, 'modified document') ?? compareShapeTypes(modifiedText().missingShapeTypes, accepted().missingShapeTypes, 'modified document');
      return failure ? fail('accept-all', failure) : pass('accept-all', modifiedHad() ? ACCEPTED_READING.modified : undefined);
    }),
    guarded('reject-all', () => {
      const failure = compareStories(originalText().stories, rejected().stories, 'original document') ?? compareLinks(originalText().links, rejected().links, 'original document') ?? compareInks(originalText().inks, rejected().inks, 'original document') ?? compareShapeTypes(originalText().missingShapeTypes, rejected().missingShapeTypes, 'original document');
      return failure ? fail('reject-all', failure) : pass('reject-all', originalHad() ? ACCEPTED_READING.original : undefined);
    }),
    guarded('formatting', () => verdict('formatting', formattingFailure(modifiedText().stories, accepted().stories, false))),
    guarded('numbering', () => verdict('numbering', numberingFailure(modifiedText().stories, accepted().stories) ?? otherFormsFailure(modifiedText().otherForms, accepted().otherForms) ?? otherFormsFailure(originalText().otherForms, rejected().otherForms, 'original'))),
    guarded('completeness', () => {
      const problems = [
        ...unreadText(original, [originalText()], 'original document', originalDeleted(), true),
        ...unreadText(modified, [modifiedText()], 'modified document', modifiedDeleted(), true),
        ...unreadText(output, [accepted(), rejected()], 'output'),
      ];
      const failure = completenessFailure(problems);
      return failure ? fail('completeness', failure) : pass('completeness', coverageNote(accepted().stories));
    }),
    guarded('structure', () => verdict('structure', firstOf(structureProblems(output)))),
  ];

  return finish('tracked-changes', checks);
}

export interface PdfCheckInput {
  /** The static redline the PDF was made from: the very file the Checker has already passed. */
  staticRedline: Uint8Array;
  /** The PDF to be checked. */
  pdf: Uint8Array;
}

/**
 * Which colours this redline shows insertions and deletions in, read from its own legend (the redline itself was
 * checked against the uploads on that point).
 */
function coloursInLegend(reading: StoryReading): ChangeColours {
  const legendHas = (line: string): boolean => reading.stories.some((story) => story.key === 'body' && story.paragraphs.slice(0, 30).includes(line));
  return {
    inserted: legendHas(INSERTED_LEGEND.alternative) ? INSERTED_COLOUR.alternative : INSERTED_COLOUR.standard,
    deleted: legendHas(DELETED_LEGEND.alternative) ? DELETED_COLOUR.alternative : DELETED_COLOUR.standard,
  };
}

/** Check a PDF against the static redline it was made from (check 9 of PLAN.md). */
export async function checkPdf(input: PdfCheckInput): Promise<CheckReport> {
  const failBoth = (message: string): CheckReport => ({ output: 'pdf', passed: false, checks: CHECKS_FOR.pdf.map((id) => fail(id, { message })) });
  let isPdfError = (_error: unknown): boolean => false;
  let result: Awaited<ReturnType<typeof import('./pdf-check').comparePdf>>;
  try {
    const [{ PdfError, readPdf }, { comparePdf }] = await Promise.all([import('./pdf'), import('./pdf-check')]);
    isPdfError = (error) => error instanceof PdfError;
    const redline = await DocxPackage.open(input.staticRedline);
    const pdf = await readPdf(input.pdf);
    const standard = readStories(redline, 'all', 'static');
    const colours = coloursInLegend(standard);
    result = comparePdf(colours.inserted !== INSERTED_COLOUR.standard || colours.deleted !== DELETED_COLOUR.standard ? readStories(redline, 'all', 'static', colours) : standard, pdf);
  } catch (error) {
    return failBoth(isPdfError(error) ? (error as Error).message : describe(error));
  }
  const checks: CheckResult[] = [
    verdict('pdf-text', result.text, result.note),
    // Colours can only be vouched for where the text itself was found.
    verdict('pdf-colours', result.colours ?? (result.text ? { message: 'This could not be checked because the text does not match (see the text check).' } : undefined)),
  ];
  return finish('pdf', checks);
}

/**
 * The letters, digits, brackets and key legal/currency/math symbols of a text, each with how often it occurs
 * (capitals, compatibility forms and hyphen/minus variants folded together). The paragraph sign is counted with them:
 * the note the redline prints where a paragraph break came or went with no word changed begins with one, and a PDF
 * that lost the note would show nothing of that change (Stage 9).
 */
function inventory(text: Iterable<string>, into = new Map<string, number>()): Map<string, number> {
  for (const piece of text) {
    // (A sharp s set in capitals is printed "SS" by one converter and as the capital sharp s by the other.)
    for (const c of piece.normalize('NFKC').toLowerCase().replace(/ß/g, 'ss').replace(/[\u2010\u2011\u2212]/g, '-')) {
      if (/[\p{L}\p{N}\[\](){}¶$£€%.,\-/+=]/u.test(c)) into.set(c, (into.get(c) ?? 0) + 1);
    }
  }
  return into;
}

/** A PDF states a colour to a few decimal places: allow +-1 per channel for rounding. */
function isColour(colour: string, target: string): boolean {
  if (colour.length !== 6) return false;
  for (let i = 0; i < 6; i += 2) if (Math.abs(parseInt(colour.slice(i, i + 2), 16) - parseInt(target.slice(i, i + 2), 16)) > 1) return false;
  return true;
}

/**
 * Is all of the static redline's text in the PDF, with its change colours preserved? Every letter, digit, bracket and
 * key symbol of the redline's main text, notes and body text boxes must be printed at least as often as the redline
 * holds it, ignoring headers and footers (including text boxes anchored in them) and characters strictly inside the
 * header/footer margin bands after page 1 so repeated headers/footers cannot mask missing body text. When the redline
 * has visible changed text outside the cover page, its change colour must also be drawn after page 1.
 */
export async function checkPdfComplete(input: PdfCheckInput): Promise<CheckReport> {
  let failure: CheckFailure | undefined;
  let note: string | undefined;
  let isPdfError = (_error: unknown): boolean => false;
  try {
    const [{ isBlank, PdfError, readPdf }, { marginsOf }] = await Promise.all([import('./pdf'), import('./changed-pages')]);
    isPdfError = (error) => error instanceof PdfError;
    const redline = await DocxPackage.open(input.staticRedline);
    const pdf = await readPdf(input.pdf);
    const standard = readStories(redline, 'all', 'static');
    const colours = coloursInLegend(standard);
    const reading = colours.inserted !== INSERTED_COLOUR.standard || colours.deleted !== DELETED_COLOUR.standard ? readStories(redline, 'all', 'static', colours) : standard;

    const isHeaderStory = (story: { kind: string; key: string }): boolean => story.kind === 'header' || story.key.startsWith('header/');
    const isFooterStory = (story: { kind: string; key: string }): boolean => story.kind === 'footer' || story.key.startsWith('footer/');

    const wanted = new Map<string, number>();
    const expectedKinds = new Set<StaticKind>();
    let hasCover = false;
    for (const story of reading.stories) {
      if (isHeaderStory(story) || isFooterStory(story)) continue;
      for (const paragraph of story.details) {
        if (paragraph.cover) hasCover = true;
        const shown: string[] = [];
        for (let i = 0; i < paragraph.text.length; i++) {
          const code = paragraph.meta.charCodeAt(i);
          if ((code & CHAR.isText) === 0 || (code & FORMAT.hidden) !== 0) continue;
          const ch = paragraph.text[i]!;
          shown.push(ch);
          if (!paragraph.cover && !isBlank(ch)) {
            const kind = kindOfCode(code);
            if (kind) expectedKinds.add(kind);
          }
        }
        inventory(shown, wanted);
      }
    }

    const margins = marginsOf(redline.xml(redline.mainDocumentPart()));
    const hasHeaders = reading.stories.some(isHeaderStory);
    const hasFooters = reading.stories.some(isFooterStory);
    const bodyChars = pdf.chars.filter((char) => {
      if (char.page <= 1) return true;
      const [, height] = pdf.sizes[char.page - 1] ?? [0, 0];
      const [, floor] = pdf.origins[char.page - 1] ?? [0, 0];
      const banded = margins.top > 0 && margins.bottom > 0 && margins.top + margins.bottom < height;
      if (!banded) return true;
      if (hasHeaders && margins.top > 2 && char.y - floor > height - margins.top + 2) return false;
      if (hasFooters && margins.bottom > 2 && char.y + char.size - floor < margins.bottom - 2) return false;
      return true;
    });

    const printed = inventory(bodyChars.map((char) => char.c));
    const short = [...wanted].map(([c, n]) => [c, n - (printed.get(c) ?? 0)] as const).filter(([, n]) => n > 0);
    const total = [...wanted.values()].reduce((sum, n) => sum + n, 0);
    if (short.length > 0) {
      const lacking = short.reduce((sum, [, n]) => sum + n, 0);
      failure = {
        message: "The PDF does not hold all of the redline's text.",
        expected: `${total} letters, digits, brackets and symbols`,
        found: `${lacking} fewer: ${short
          .sort((a, b) => b[1] - a[1])
          .slice(0, 8)
          .map(([c, n]) => `"${c}" ${n} time${n === 1 ? '' : 's'}`)
          .join(', ')}`,
      };
    } else {
      const colourPool = hasCover ? bodyChars.filter((char) => char.page > 1) : bodyChars;
      const checkedTargets: { hex: string; label: string }[] = [];
      if (expectedKinds.has('inserted')) checkedTargets.push({ hex: colours.inserted, label: 'Inserted' });
      if (expectedKinds.has('deleted')) checkedTargets.push({ hex: colours.deleted, label: 'Deleted' });
      if (expectedKinds.has('movedFrom') || expectedKinds.has('movedTo')) checkedTargets.push({ hex: '008000', label: 'Moved' });
      for (const { hex, label } of checkedTargets) {
        if (!colourPool.some((char) => isColour(char.color, hex))) {
          failure = {
            message: 'The PDF is missing the marking colour for changed text.',
            expected: `${label} text drawn in #${hex}`,
            found: `no #${hex} text found${hasCover ? ' after the cover page' : ''}`,
          };
          break;
        }
      }
      if (!failure) note = `${total} letters, digits, brackets and symbols accounted for on ${pdf.pages} page${pdf.pages === 1 ? '' : 's'}.`;
    }
  } catch (error) {
    failure = { message: isPdfError(error) ? (error as Error).message : describe(error) };
  }
  const check = verdict(PDF_COMPLETE, failure, note);
  return { output: 'pdf', passed: check.passed, checks: [check] };
}

export interface ChangedPagesCheckInput extends PdfCheckInput {
  /** The changed-pages PDF to be checked: said to hold the cover page of `pdf` and every page of it on which a change is marked. */
  changedPages: Uint8Array;
}

/**
 * Check the changed-pages PDF against the PDF it was cut from: every page on which a change is marked is in it,
 * and every page of it is a page of that PDF, unaltered and in order (see changed-pages.ts).
 */
export async function checkChangedPages(input: ChangedPagesCheckInput): Promise<CheckReport> {
  const ids = CHECKS_FOR['changed-pages-pdf'];
  let isPdfError = (_error: unknown): boolean => false;
  let result: Awaited<ReturnType<typeof import('./changed-pages').compareChangedPages>>;
  try {
    const [{ PdfError, readPdf }, { compareChangedPages, marginsOf }] = await Promise.all([import('./pdf'), import('./changed-pages')]);
    isPdfError = (error) => error instanceof PdfError;
    const redline = await DocxPackage.open(input.staticRedline);
    const colours = coloursInLegend(readStories(redline, 'all', 'static'));
    const margins = marginsOf(redline.xml(redline.mainDocumentPart()));
    const full = await readPdf(input.pdf);
    let extract: Awaited<ReturnType<typeof readPdf>>;
    try {
      extract = await readPdf(input.changedPages);
    } catch (error) {
      throw new PdfError(error instanceof PdfError ? error.message.replace(/^The (file|PDF)/, 'The changed-pages PDF') : 'The changed-pages PDF could not be read.');
    }
    result = compareChangedPages(full, extract, colours, margins);
  } catch (error) {
    const failure = { message: isPdfError(error) ? (error as Error).message : describe(error) };
    return { output: 'changed-pages-pdf', passed: false, checks: ids.map((id) => fail(id, failure)) };
  }
  return finish('changed-pages-pdf', [verdict('changed-pages-kept', result.kept, result.kept ? undefined : result.note), verdict('changed-pages-true', result.faithful)]);
}

export interface StaticCheckInput extends CheckInput {
  /** The file names and comparison time the cover page must show, as given to the user. They come from the page, not from the Producer. */
  originalName: string;
  modifiedName: string;
  comparedAt: string;
}

/** For an upload with tracked changes of its own: its reading with those changes rejected, used only to see which notes deleted text refers to. */
const deletedSide = (upload: DocxPackage, hasTracked = hadTrackedChanges(upload)): StoryReading[] => (hasTracked ? [readStories(upload, 'rejected')] : []);

/**
 * Whether a document's own text (main text, headers, footers, notes) carries the standard look of a change:
 * blue with a double underline (an insertion), or red and struck through (a deletion).
 */
function usesLookIn(upload: DocxPackage, usesLook: (root: XmlElement, styles?: Styles) => boolean): boolean {
  // Headers and footers no section refers to are not document content, and are not carried into the redline.
  const main = upload.mainDocumentPart();
  const styles = new Styles(upload, main);
  const referenced = new Set([...upload.relationshipsOfType(main, 'header'), ...upload.relationshipsOfType(main, 'footer')].filter((r) => referencedIn(upload.xml(main), r.id)).map((r) => r.partName));
  for (const partName of upload.partNames) {
    if (!isXmlPart(partName)) continue;
    const root = upload.xml(partName);
    if (root.ns !== NS.w || !['document', 'hdr', 'ftr', 'footnotes', 'endnotes', 'comments'].includes(root.name)) continue;
    if ((root.name === 'hdr' || root.name === 'ftr') && !referenced.has(partName)) continue;
    // The upload is compared as if its own tracked changes had been accepted: text they delete does not count.
    if (usesLook(withoutDeleted(root), styles)) return true;
  }
  return false;
}

function referencedIn(root: XmlElement, id: string): boolean {
  if (root.ns === NS.w && (root.name === 'headerReference' || root.name === 'footerReference') && [...root.attributes].some(([key, value]) => key.startsWith(`${NS.r}|`) && value === id)) return true;
  return root.children.some((c) => referencedIn(c, id));
}

/** A copy without what the document's own tracked changes delete: deleted and moved-away text, and paragraph marks flagged as deleted. */
function withoutDeleted(element: XmlElement): XmlElement {
  const kept: XmlElement[] = [];
  for (const c of element.children) {
    if (c.ns === NS.w && (c.name === 'del' || c.name === 'moveFrom') && !(element.ns === NS.w && ['rPr', 'trPr', 'tcPr', 'numPr', 'tblPrEx'].includes(element.name))) continue;
    if (c.ns === NS.w && c.name === 'pPr') {
      const mark = c.children.find((x) => x.ns === NS.w && x.name === 'rPr');
      if (mark && mark.children.some((x) => x.ns === NS.w && (x.name === 'del' || x.name === 'moveFrom'))) {
        kept.push({ ...c, children: c.children.filter((x) => x !== mark) });
        continue;
      }
    }
    kept.push(withoutDeleted(c));
  }
  return { ...element, children: kept };
}

/** Whether an upload holds tracked changes of its own (it is then read as if they had all been accepted). */
const hadTrackedChanges = (upload: DocxPackage): boolean => leftoverTrackedChanges(upload).length > 0;
const ACCEPTED_READING = {
  original: 'The original contained tracked changes of its own; it was read as if they had all been accepted.',
  modified: 'The modified document contained tracked changes of its own; it was read as if they had all been accepted.',
} as const;

/**
 * Check a static redline Word file (checks 3, 4, 5, 6, 7 and 8 of PLAN.md,
 * the marking of formatting changes, and clause numbers). Changes are
 * recognised by their formatting alone, exactly as a reader would see them.
 */
export async function checkStaticRedline(input: StaticCheckInput): Promise<CheckReport> {
  const opened = await open(input, 'static-redline');
  if ('checks' in opened) return opened;
  const { original, modified, output } = opened;

  const cache = new Map<string, StoryReading>();
  const reading = (name: string, make: () => StoryReading): StoryReading => {
    let value = cache.get(name);
    if (!value) cache.set(name, (value = make()));
    return value;
  };
  const originalText = (): StoryReading => reading('original', () => (input.uploads ? (input.uploads.originalText ??= readStories(original, 'accepted')) : readStories(original, 'accepted')));
  const modifiedText = (): StoryReading => reading('modified', () => (input.uploads ? (input.uploads.modifiedText ??= readStories(modified, 'accepted')) : readStories(modified, 'accepted')));
  const originalHad = (): boolean => (input.uploads ? (input.uploads.originalHadTracked ??= hadTrackedChanges(original)) : hadTrackedChanges(original));
  const modifiedHad = (): boolean => (input.uploads ? (input.uploads.modifiedHadTracked ??= hadTrackedChanges(modified)) : hadTrackedChanges(modified));
  const originalDeleted = (): StoryReading[] => (input.uploads ? (input.uploads.originalDeleted ??= deletedSide(original, originalHad())) : deletedSide(original, originalHad()));
  const modifiedDeleted = (): StoryReading[] => (input.uploads ? (input.uploads.modifiedDeleted ??= deletedSide(modified, modifiedHad())) : deletedSide(modified, modifiedHad()));
  // Whether insertions must be shown in the alternative colour is the Checker's own finding, from the uploads themselves.
  const alternativeInsertionColour = usesLookIn(original, usesInsertionLook) || usesLookIn(modified, usesInsertionLook);
  const alternativeDeletionColour = usesLookIn(original, usesDeletionLook) || usesLookIn(modified, usesDeletionLook);
  const colours: ChangeColours = {
    inserted: alternativeInsertionColour ? INSERTED_COLOUR.alternative : INSERTED_COLOUR.standard,
    deleted: alternativeDeletionColour ? DELETED_COLOUR.alternative : DELETED_COLOUR.standard,
  };
  const newSide = (): StoryReading => reading('new', () => readStories(output, 'accepted', 'static', colours));
  const oldSide = (): StoryReading => reading('old', () => readStories(output, 'rejected', 'static', colours));
  // The original and the redline's old side, lined up where a layout note stands (layout-notes.ts). Where a note's
  // claim does not hold, every check that reads the old side fails with that finding.
  let lined: Aligned | CheckFailure | undefined;
  const onOldSide = (check: (original: Story[], old: Story[]) => CheckFailure | undefined): CheckFailure | undefined => {
    if (!lined) {
      lined = alignLayoutNotes(originalText().stories, oldSide().stories);
      // And where a paragraph break that a note stands for is joined: the spaces at that very place (break-notes.ts).
      if (!('message' in lined)) lined = { original: foldSpacesAtNotedBreaks(lined.original, lined.output), output: lined.output };
    }
    return 'message' in lined ? lined : check(lined.original, lined.output);
  };
  // The modified document, lined up with the redline's new side in the same way.
  let linedNew: Story[] | undefined;
  const modifiedLined = (): Story[] => (linedNew ??= foldSpacesAtNotedBreaks(modifiedText().stories, newSide().stories));

  const checks: CheckResult[] = [
    guarded('static-new', () => verdict('static-new', compareStories(modifiedLined(), newSide().stories, 'modified document') ?? compareLinks(modifiedText().links, newSide().links, 'modified document') ?? compareInks(modifiedText().inks, newSide().inks, 'modified document') ?? compareShapeTypes(modifiedText().missingShapeTypes, newSide().missingShapeTypes, 'modified document'), modifiedHad() ? ACCEPTED_READING.modified : undefined)),
    // (The original's links are verified with the formatting marks: a kept word shows only the link it has now. See formatMarksFailure.)
    guarded('static-old', () => verdict('static-old', onOldSide((before, old) => compareStories(before, old, 'original document')) ?? compareInks(originalText().inks, oldSide().inks, 'original document') ?? compareShapeTypes(originalText().missingShapeTypes, oldSide().missingShapeTypes, 'original document'), originalHad() ? ACCEPTED_READING.original : undefined)),
    guarded('no-tracked-changes', () => verdict('no-tracked-changes', firstOf(leftoverTrackedChanges(output)))),
    guarded('cover-page', () => {
      const counts = countStaticChanges(output, colours);
      const note = `Counted independently: ${counts.insertions} insertions, ${counts.deletions} deletions, ${counts.moves} moves, ${counts.formattingChanges} formatting changes.`;
      // Whether an upload came with tracked changes of its own is the Checker's own finding, from the upload itself.
      const inOriginal = originalHad();
      const inModified = modifiedHad();
      const trackedChangesIn = inOriginal && inModified ? 'both' : inOriginal ? 'original' : inModified ? 'modified' : undefined;
      const expectation = { originalName: input.originalName, modifiedName: input.modifiedName, comparedAt: input.comparedAt, trackedChangesIn, alternativeInsertionColour, alternativeDeletionColour } as const;
      return verdict('cover-page', coverPageFailure(newSide().cover, newSide().coverLooks, expectation, counts), note);
    }),
    guarded('formatting', () => verdict('formatting', formattingFailure(modifiedLined(), newSide().stories, true))),
    guarded('format-marks', () => verdict('format-marks', onOldSide((before, old) => formatMarksFailure(before, old, newSide().stories)))),
    guarded('numbering', () => verdict('numbering', numberingFailure(modifiedLined(), newSide().stories) ?? otherFormsFailure(modifiedText().otherForms, newSide().otherForms) ?? otherFormsFailure(originalText().otherForms, oldSide().otherForms, 'original') ?? onOldSide((before, old) => oldNumberFailure(before, old)))),
    guarded('completeness', () => {
      const problems = [
        ...unreadText(original, [originalText()], 'original document', originalDeleted(), true),
        ...unreadText(modified, [modifiedText()], 'modified document', modifiedDeleted(), true),
        ...unreadText(output, [newSide(), oldSide()], 'output'),
        ...unshownParagraphMarks(output, colours),
      ];
      const failure = completenessFailure(problems);
      return failure ? fail('completeness', failure) : pass('completeness', coverageNote(newSide().stories));
    }),
    guarded('structure', () => verdict('structure', firstOf(structureProblems(output)))),
  ];

  return finish('static-redline', checks);
}
