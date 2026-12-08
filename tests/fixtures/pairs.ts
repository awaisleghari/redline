/**
 * Generated test pairs: small, contract-like Word documents built in code.
 *
 * Each pair has an original and a modified document that differ in exactly one,
 * known way, together with the tracked changes a correct comparison must
 * produce. Nothing here comes from a real client document.
 */
import {
  AlignmentType,
  CommentRangeEnd,
  CommentRangeStart,
  CommentReference,
  Document,
  EndnoteReferenceRun,
  ExternalHyperlink,
  Footer,
  FootnoteReferenceRun,
  HeadingLevel,
  Header,
  LevelFormat,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  Textbox,
  TextRun,
  UnderlineType,
  WidthType,
} from 'docx';

/** Which part of the Word file a change sits in. */
export type PartKind = 'body' | 'header' | 'footer' | 'footnotes' | 'endnotes';

export interface ExpectedChanges {
  /** Text of each insertion, in document order. */
  insertions: string[];
  /** Text of each deletion, in document order. */
  deletions: string[];
  /** Text of each block moved away from its original place. */
  movedFrom: string[];
  /** Text of each block moved to its new place. */
  movedTo: string[];
  /** The moved-from and moved-to marks in document order, so a move's direction is checked. */
  moveOrder: ('from' | 'to')[];
  /** Paragraphs whose paragraph mark is tracked as inserted (the paragraph itself is new). */
  insertedParagraphMarks: number;
  /** Paragraphs whose paragraph mark is tracked as deleted (the paragraph itself is gone). */
  deletedParagraphMarks: number;
  /** Table rows tracked as inserted. */
  insertedRows: number;
  /** Table rows tracked as deleted. */
  deletedRows: number;
}

export interface PairSpec {
  /** Short machine-friendly name, used in test titles and file names. */
  id: string;
  /** Plain-English description of the difference. */
  description: string;
  original: DocSpec;
  modified: DocSpec;
  /** Expected tracked changes, per part of the file. Parts not listed must have none. */
  expected: Partial<Record<PartKind, ExpectedChanges>>;
  /** What the static redline's cover page must count (checked for the pairs that state it). */
  staticCounts?: { insertions: number; deletions: number; moves: number; formattingChanges: number };
  /** Set for pairs whose formatting changed: the engine then writes formatting-change records. */
  formattingChanged?: boolean;
}

export interface BuiltPair {
  spec: PairSpec;
  original: Uint8Array;
  modified: Uint8Array;
}

/** A stretch of text with its own character formatting. */
export interface RunSpec {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  allCaps?: boolean;
}

type Block =
  | { kind: 'p'; text: string }
  | { kind: 'rich'; text: string; runs: RunSpec[] }
  | { kind: 'heading'; text: string }
  | { kind: 'endnoted'; text: string; endnoteId: number }
  | { kind: 'commented'; text: string; before: string; anchored: string; after: string; commentId: number }
  | { kind: 'linked'; text: string; before: string; linkText: string; url: string; after: string }
  | { kind: 'textbox'; text: string; lines: string[] }
  | { kind: 'numbered'; text: string }
  | { kind: 'footnoted'; text: string; footnoteId: number }
  | { kind: 'table'; rows: string[][] };

export interface DocSpec {
  blocks: Block[];
  header?: string;
  footer?: string;
  footnotes?: Record<number, string>;
  endnotes?: Record<number, string>;
  comments?: Record<number, string>;
}

const p = (text: string): Block => ({ kind: 'p', text });
/** A paragraph made of separately formatted runs. `text` is their concatenation. */
const rich = (...runs: RunSpec[]): Block => ({ kind: 'rich', text: runs.map((r) => r.text).join(''), runs });
const numbered = (text: string): Block => ({ kind: 'numbered', text });

// ---------------------------------------------------------------------------
// Shared clause text
// ---------------------------------------------------------------------------

const PARTIES =
  'This Services Agreement is made between Alpha Holdings Limited (the Supplier) and Beta Trading LLC (the Customer).';
const SERVICES = 'The Supplier shall provide the Services with reasonable skill and care.';
const PAYMENT = 'The Customer shall pay the Fees within thirty days of the date of each invoice.';
const LIABILITY = 'The total liability of the Supplier under this Agreement shall not exceed $300,000 in aggregate.';
const TERMINATION =
  'Either party may terminate this Agreement by giving ninety days written notice to the other party.';
const CONFIDENTIALITY =
  'Each party shall keep the Confidential Information of the other party secret and shall not disclose it to any third person.';
const GOVERNING_LAW = 'This Agreement is governed by the laws of England and Wales.';

/** A short list, as the rows of a two-column table. */
export const PAYMENT_METHODS = [
  ['Bank transfer', 'Credit card'],
  ['Cheque payable to the Supplier', 'Cash on delivery'],
];

const BASE: Block[] = [p(PARTIES), p(SERVICES), p(PAYMENT), p(LIABILITY), p(TERMINATION), p(GOVERNING_LAW)];

const none = (): ExpectedChanges => ({
  insertions: [],
  deletions: [],
  movedFrom: [],
  movedTo: [],
  moveOrder: [],
  insertedParagraphMarks: 0,
  deletedParagraphMarks: 0,
  insertedRows: 0,
  deletedRows: 0,
});
const changes = (partial: Partial<ExpectedChanges>): ExpectedChanges => ({ ...none(), ...partial });

/** Replace the one block whose text equals `from`. Throws if it is not there exactly once. */
export function replaceBlock(blocks: Block[], from: string, to: Block): Block[] {
  const hits = blocks.filter((b) => b.kind !== 'table' && b.text === from).length;
  if (hits !== 1) throw new Error(`expected exactly one block with text "${from}", found ${hits}`);
  return blocks.map((b) => (b.kind !== 'table' && b.text === from ? to : b));
}

// ---------------------------------------------------------------------------
// The pairs
// ---------------------------------------------------------------------------

const ASSIGNMENT = 'Neither party may assign this Agreement without the prior written consent of the other party.';

const FEE_TABLE = [
  ['Service', 'Monthly fee'],
  ['Hosting', 'USD 4,000'],
  ['Support', 'USD 1,500'],
];
const FEE_TABLE_MODIFIED = [
  ['Service', 'Monthly fee'],
  ['Hosting', 'USD 4,000'],
  ['Support', 'USD 2,500'],
];

const LIST_INTRO = 'The Supplier shall deliver the following:';
const LIST = [
  'a project plan within ten Business Days;',
  'a monthly progress report;',
  'the final deliverables by the Completion Date.',
];
const NEW_LIST_ITEM = 'a risk register updated every quarter;';

export const PAIR_SPECS: PairSpec[] = [
  {
    id: 'one-word-change',
    description: 'One word is replaced in a sentence.',
    original: { blocks: BASE },
    modified: {
      blocks: replaceBlock(BASE, SERVICES, p('The Supplier shall provide the Services with exceptional skill and care.')),
    },
    expected: { body: changes({ deletions: ['reasonable'], insertions: ['exceptional'] }) },
  },
  {
    id: 'number-change',
    description: 'A money amount changes from $300,000 to $30,000.',
    original: { blocks: BASE },
    modified: {
      blocks: replaceBlock(
        BASE,
        LIABILITY,
        p('The total liability of the Supplier under this Agreement shall not exceed $30,000 in aggregate.'),
      ),
    },
    expected: { body: changes({ deletions: ['$300,000'], insertions: ['$30,000'] }) },
  },
  {
    id: 'inserted-paragraph',
    description: 'A whole new paragraph is added.',
    original: { blocks: BASE },
    modified: { blocks: [...BASE.slice(0, 5), p(ASSIGNMENT), ...BASE.slice(5)] },
    expected: { body: changes({ insertions: [ASSIGNMENT], insertedParagraphMarks: 1 }) },
  },
  {
    id: 'deleted-paragraph',
    description: 'A whole paragraph is removed.',
    original: { blocks: BASE },
    modified: { blocks: BASE.filter((b) => b.kind === 'table' || b.text !== PAYMENT) },
    expected: { body: changes({ deletions: [PAYMENT], deletedParagraphMarks: 1 }) },
  },
  {
    id: 'moved-paragraph',
    description: 'A paragraph is moved, unchanged, from near the top to near the bottom.',
    original: { blocks: [p(PARTIES), p(CONFIDENTIALITY), p(SERVICES), p(PAYMENT), p(LIABILITY), p(TERMINATION), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(SERVICES), p(PAYMENT), p(LIABILITY), p(TERMINATION), p(CONFIDENTIALITY), p(GOVERNING_LAW)] },
    // The clause leaves its old place near the top ('from' comes first in the
    // document) and arrives near the bottom; both paragraph marks are tracked.
    expected: {
      body: changes({
        movedFrom: [CONFIDENTIALITY],
        movedTo: [CONFIDENTIALITY],
        moveOrder: ['from', 'to'],
        insertedParagraphMarks: 1,
        deletedParagraphMarks: 1,
      }),
    },
  },
  {
    id: 'table-cell-change',
    description: 'One cell of a table changes.',
    original: { blocks: [p(PARTIES), p(PAYMENT), { kind: 'table', rows: FEE_TABLE }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(PAYMENT), { kind: 'table', rows: FEE_TABLE_MODIFIED }, p(GOVERNING_LAW)] },
    expected: { body: changes({ deletions: ['1,500'], insertions: ['2,500'] }) },
  },
  {
    id: 'header-change',
    description: 'The page header changes; the body is identical.',
    original: { blocks: BASE, header: 'Draft 1 - Confidential', footer: 'Alpha Holdings Limited' },
    modified: { blocks: BASE, header: 'Draft 2 - Confidential', footer: 'Alpha Holdings Limited' },
    expected: { header: changes({ deletions: ['1'], insertions: ['2'] }) },
  },
  {
    id: 'footnote-change',
    description: 'The text of a footnote changes; the body is identical.',
    original: {
      blocks: replaceBlock(BASE, PAYMENT, { kind: 'footnoted', text: PAYMENT, footnoteId: 1 }),
      footnotes: { 1: 'Fees are stated exclusive of value added tax.' },
    },
    modified: {
      blocks: replaceBlock(BASE, PAYMENT, { kind: 'footnoted', text: PAYMENT, footnoteId: 1 }),
      footnotes: { 1: 'Fees are stated inclusive of value added tax.' },
    },
    expected: { footnotes: changes({ deletions: ['exclusive'], insertions: ['inclusive'] }) },
  },
  {
    id: 'numbered-list-change',
    description: 'A new item is added in the middle of an automatically numbered list.',
    original: { blocks: [p(PARTIES), p(LIST_INTRO), ...LIST.map(numbered), p(GOVERNING_LAW)] },
    modified: {
      blocks: [p(PARTIES), p(LIST_INTRO), numbered(LIST[0]!), numbered(LIST[1]!), numbered(NEW_LIST_ITEM), numbered(LIST[2]!), p(GOVERNING_LAW)],
    },
    expected: { body: changes({ insertions: [NEW_LIST_ITEM], insertedParagraphMarks: 1 }) },
  },
];

/**
 * Further pairs, beyond the nine the plan lists, covering parts of a Word file
 * the Checker must also read: footers, endnotes, text boxes, comments, table
 * rows, character formatting, and several changes at once.
 */
const FORMATTED_SERVICES: RunSpec[] = [
  { text: 'The Supplier shall provide the ' },
  { text: 'Services', bold: true },
  { text: ' with ' },
  { text: 'reasonable skill and care', italic: true },
  { text: ', and ' },
  { text: 'time is of the essence', underline: true },
  { text: '. ' },
  { text: 'Important', allCaps: true },
  { text: ' terms follow.' },
];

export const EXTRA_PAIR_SPECS: PairSpec[] = [
  {
    id: 'footer-change',
    description: 'The page footer changes; the body and header are identical.',
    original: { blocks: BASE, header: 'Confidential', footer: 'Alpha Holdings Limited' },
    modified: { blocks: BASE, header: 'Confidential', footer: 'Alpha Holdings plc' },
    expected: { footer: changes({ deletions: ['Limited'], insertions: ['plc'] }) },
  },
  {
    id: 'endnote-change',
    description: 'The text of an endnote changes; the body is identical.',
    original: {
      blocks: replaceBlock(BASE, GOVERNING_LAW, { kind: 'endnoted', text: GOVERNING_LAW, endnoteId: 1 }),
      endnotes: { 1: 'The courts of England have exclusive jurisdiction.' },
    },
    modified: {
      blocks: replaceBlock(BASE, GOVERNING_LAW, { kind: 'endnoted', text: GOVERNING_LAW, endnoteId: 1 }),
      endnotes: { 1: 'The courts of England have non-exclusive jurisdiction.' },
    },
    // The engine treats the hyphen as a word boundary, so only "non-" is new.
    expected: { endnotes: changes({ insertions: ['non-'] }) },
  },
  {
    id: 'text-box-change',
    description: 'A word changes inside a text box.',
    original: { blocks: [p(PARTIES), { kind: 'textbox', text: '', lines: ['Signed for and on behalf of the Supplier', 'Director'] }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'textbox', text: '', lines: ['Signed for and on behalf of the Supplier', 'Secretary'] }, p(GOVERNING_LAW)] },
    // The engine does not compare inside a text box: it replaces the whole box,
    // deleting the old one and inserting the new one (each in its own paragraph).
    expected: {
      body: changes({
        deletions: ['Signed for and on behalf of the SupplierDirector'],
        insertions: ['Signed for and on behalf of the SupplierSecretary'],
        insertedParagraphMarks: 1,
        deletedParagraphMarks: 1,
      }),
    },
  },
  {
    id: 'comment-kept',
    description: 'A word changes in a document that carries a reviewer comment on other text.',
    original: {
      blocks: [
        p(PARTIES),
        { kind: 'commented', text: PAYMENT, before: 'The Customer shall pay the Fees within ', anchored: 'thirty days', after: ' of the date of each invoice.', commentId: 0 },
        p(SERVICES),
        p(GOVERNING_LAW),
      ],
      comments: { 0: 'Check the payment period with the client.' },
    },
    modified: {
      blocks: [
        p(PARTIES),
        { kind: 'commented', text: PAYMENT, before: 'The Customer shall pay the Fees within ', anchored: 'thirty days', after: ' of the date of each invoice.', commentId: 0 },
        p('The Supplier shall provide the Services with exceptional skill and care.'),
        p(GOVERNING_LAW),
      ],
      comments: { 0: 'Check the payment period with the client.' },
    },
    expected: { body: changes({ deletions: ['reasonable'], insertions: ['exceptional'] }) },
  },
  {
    id: 'table-row-added',
    description: 'A row is added to a table.',
    original: { blocks: [p(PARTIES), { kind: 'table', rows: FEE_TABLE.slice(0, 2) }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'table', rows: FEE_TABLE }, p(GOVERNING_LAW)] },
    expected: { body: changes({ insertions: ['Support', 'USD 1,500'], insertedRows: 1, insertedParagraphMarks: 2 }) },
  },
  {
    id: 'table-row-deleted',
    description: 'A row is removed from a table.',
    original: { blocks: [p(PARTIES), { kind: 'table', rows: FEE_TABLE }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'table', rows: FEE_TABLE.slice(0, 2) }, p(GOVERNING_LAW)] },
    expected: { body: changes({ deletions: ['Support', 'USD 1,500'], deletedRows: 1, deletedParagraphMarks: 2 }) },
  },
  {
    id: 'hyperlink-address-change',
    description: 'A web link keeps its wording but points to a new address, and one word changes elsewhere.',
    original: {
      blocks: [p(PARTIES), { kind: 'linked', text: '', before: 'The terms are published at ', linkText: 'our website', url: 'https://example.com/terms-2025', after: '.' }, p(SERVICES), p(GOVERNING_LAW)],
    },
    modified: {
      blocks: [
        p(PARTIES),
        { kind: 'linked', text: '', before: 'The terms are published at ', linkText: 'our website', url: 'https://example.com/terms-2026', after: '.' },
        p('The Supplier shall provide the Services with exceptional skill and care.'),
        p(GOVERNING_LAW),
      ],
    },
    // The engine tracks a changed address as the old link's words deleted and the new link's words inserted.
    expected: { body: changes({ deletions: ['our website', 'reasonable'], insertions: ['our website', 'exceptional'] }) },
    // The static redline shows the re-pointed words once, shaded (owner's decision, 2026-11-27): one formatting change.
    staticCounts: { insertions: 1, deletions: 1, moves: 0, formattingChanges: 1 },
  },
  {
    id: 'table-became-list',
    description: 'A list of payment methods is taken out of a table and set as plain paragraphs, word for word; one word changes elsewhere.',
    original: { blocks: [p(PARTIES), p(SERVICES), { kind: 'table', rows: PAYMENT_METHODS }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p('The Supplier shall provide the Services with exceptional skill and care.'), ...PAYMENT_METHODS.flat().map(p), p(GOVERNING_LAW)] },
    // Word can record this only as the table removed and the paragraphs added; the tracked-changes file keeps that form.
    expected: {
      body: changes({
        deletions: ['reasonable', ...PAYMENT_METHODS.flat()],
        insertions: ['exceptional', ...PAYMENT_METHODS.flat()],
        insertedParagraphMarks: 4,
        deletedParagraphMarks: 4,
        deletedRows: 2,
      }),
    },
    // The static redline shows the list once, unmarked, under one shaded note (owner's decision, 2026-11-27).
    staticCounts: { insertions: 1, deletions: 1, moves: 0, formattingChanges: 1 },
  },
  {
    id: 'list-became-table',
    description: 'Plain paragraphs are set out as a table, word for word; nothing else changes.',
    original: { blocks: [p(PARTIES), ...PAYMENT_METHODS.flat().map(p), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'table', rows: PAYMENT_METHODS }, p(GOVERNING_LAW)] },
    expected: {
      body: changes({ deletions: PAYMENT_METHODS.flat(), insertions: PAYMENT_METHODS.flat(), insertedParagraphMarks: 4, deletedParagraphMarks: 4, insertedRows: 2 }),
    },
    staticCounts: { insertions: 0, deletions: 0, moves: 0, formattingChanges: 1 },
  },
  {
    id: 'link-added-to-word',
    description: 'A word that was plain text becomes a web link; no wording changes.',
    original: { blocks: [p(PARTIES), p('The Client shall pay the Fees.'), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'linked', text: '', before: 'The ', linkText: 'Client', url: 'https://example.com/client', after: ' shall pay the Fees.' }, p(GOVERNING_LAW)] },
    // Word can record a new link only as the word removed and added again; the tracked-changes file keeps that form.
    expected: { body: changes({ deletions: ['Client'], insertions: ['Client'] }) },
    staticCounts: { insertions: 0, deletions: 0, moves: 0, formattingChanges: 1 },
  },
  {
    id: 'link-removed-from-word',
    description: 'A word that was a web link becomes plain text, and a word changes elsewhere in the sentence.',
    original: { blocks: [p(PARTIES), { kind: 'linked', text: '', before: 'The ', linkText: 'Client', url: 'https://example.com/client', after: ' shall pay the Fees.' }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p('The Client shall pay the Charges.'), p(GOVERNING_LAW)] },
    expected: { body: changes({ deletions: ['Client', 'Fees'], insertions: ['Client', 'Charges'] }) },
    staticCounts: { insertions: 1, deletions: 1, moves: 0, formattingChanges: 1 },
  },
  {
    id: 'formatting-only-change',
    description: 'No wording changes: a phrase is made bold, another loses its italics, and a third is underlined.',
    original: {
      blocks: [
        p(PARTIES),
        rich({ text: 'The Supplier shall provide the Services with reasonable skill and care.' }),
        rich({ text: 'Payment is due ' }, { text: 'promptly', italic: true }, { text: ' on receipt of each invoice.' }),
        p(GOVERNING_LAW),
      ],
    },
    modified: {
      blocks: [
        p(PARTIES),
        rich({ text: 'The Supplier shall provide the Services with ' }, { text: 'reasonable skill', bold: true }, { text: ' and care.' }),
        rich({ text: 'Payment is due promptly on receipt of ' }, { text: 'each invoice', underline: true }, { text: '.' }),
        p(GOVERNING_LAW),
      ],
    },
    expected: {},
    formattingChanged: true,
    staticCounts: { insertions: 0, deletions: 0, moves: 0, formattingChanges: 3 },
  },
  {
    id: 'numbered-clause-deleted',
    description: 'The second item of an automatically numbered list is deleted, so the later items renumber.',
    original: { blocks: [p(PARTIES), p(LIST_INTRO), numbered(LIST[0]!), numbered(NEW_LIST_ITEM), numbered(LIST[1]!), numbered(LIST[2]!), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(LIST_INTRO), numbered(LIST[0]!), numbered(LIST[1]!), numbered(LIST[2]!), p(GOVERNING_LAW)] },
    expected: { body: changes({ deletions: [NEW_LIST_ITEM], deletedParagraphMarks: 1 }) },
    staticCounts: { insertions: 0, deletions: 1, moves: 0, formattingChanges: 0 },
  },
  {
    id: 'numbered-clause-moved',
    description: 'The first item of an automatically numbered list is moved to the end of the list.',
    original: { blocks: [p(PARTIES), p(LIST_INTRO), numbered(NEW_LIST_ITEM), numbered(LIST[0]!), numbered(LIST[1]!), numbered(LIST[2]!), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(LIST_INTRO), numbered(LIST[0]!), numbered(LIST[1]!), numbered(LIST[2]!), numbered(NEW_LIST_ITEM), p(GOVERNING_LAW)] },
    expected: {
      body: changes({ movedFrom: [NEW_LIST_ITEM], movedTo: [NEW_LIST_ITEM], moveOrder: ['from', 'to'], insertedParagraphMarks: 1, deletedParagraphMarks: 1 }),
    },
    staticCounts: { insertions: 0, deletions: 0, moves: 1, formattingChanges: 0 },
  },
  {
    id: 'moved-block',
    description: 'Three consecutive paragraphs are moved together, unchanged, from near the top to near the bottom.',
    original: { blocks: [p(PARTIES), p(CONFIDENTIALITY), p(ASSIGNMENT), p(TERMINATION), p(SERVICES), p(PAYMENT), p(LIABILITY), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(SERVICES), p(PAYMENT), p(LIABILITY), p(CONFIDENTIALITY), p(ASSIGNMENT), p(TERMINATION), p(GOVERNING_LAW)] },
    expected: {
      body: changes({
        movedFrom: [CONFIDENTIALITY, ASSIGNMENT, TERMINATION],
        movedTo: [CONFIDENTIALITY, ASSIGNMENT, TERMINATION],
        moveOrder: ['from', 'from', 'from', 'to', 'to', 'to'],
        insertedParagraphMarks: 3,
        deletedParagraphMarks: 3,
      }),
    },
  },
  {
    id: 'formatted-text-word-change',
    description: 'One word changes in a paragraph that has bold, italic, underlined and all-capitals text.',
    original: { blocks: [p(PARTIES), rich(...FORMATTED_SERVICES), p(GOVERNING_LAW)] },
    modified: {
      blocks: [
        p(PARTIES),
        rich(...FORMATTED_SERVICES.map((run) => (run.text === ' terms follow.' ? { ...run, text: ' provisions follow.' } : run))),
        p(GOVERNING_LAW),
      ],
    },
    expected: { body: changes({ deletions: ['terms'], insertions: ['provisions'] }) },
  },
  {
    id: 'several-changes',
    description: 'A word change, a number change and a rewritten clause in one document, with header and footnote changes.',
    original: {
      blocks: replaceBlock(BASE, PAYMENT, { kind: 'footnoted', text: PAYMENT, footnoteId: 1 }),
      header: 'Draft 1 - Confidential',
      footnotes: { 1: 'Fees are stated exclusive of value added tax.' },
    },
    modified: {
      blocks: [
        p(PARTIES),
        p('The Supplier shall provide the Services with exceptional skill and care.'),
        { kind: 'footnoted', text: PAYMENT, footnoteId: 1 },
        p('The total liability of the Supplier under this Agreement shall not exceed $30,000 in aggregate.'),
        p(ASSIGNMENT),
        p(GOVERNING_LAW),
      ],
      header: 'Draft 2 - Confidential',
      footnotes: { 1: 'Fees are stated inclusive of value added tax.' },
    },
    expected: {
// The termination clause is replaced by the assignment clause in the same
      // position; the two share enough words that the engine shows it as one
      // paragraph edited word by word, not as a delete plus an insert.
      body: changes({
        insertions: ['exceptional', '$30,000', 'Neither', 'assign', 'without the prior', 'consent of'],
        deletions: ['reasonable', '$300,000', 'Either', 'terminate', 'by giving ninety days', 'notice to'],
      }),
      header: changes({ deletions: ['1'], insertions: ['2'] }),
      footnotes: changes({ deletions: ['exclusive'], insertions: ['inclusive'] }),
    },
  },
];

/**
 * Pairs found by the Stage 3 independent review to be wrongly withheld. They are
 * checked by the Checker only (both outputs must pass every check); the exact
 * tracked changes the engine writes for them are not pinned down here.
 */
export const CHECK_ONLY_PAIRS: { id: string; description: string; original: DocSpec; modified: DocSpec }[] = [
  // Stage 9: changes of a paragraph mark alone. Nothing is printed for them but a shaded note that says so.
  {
    id: 'paragraph-divided',
    description: 'One clause is divided into two, with no word changed.',
    original: { blocks: [p(PARTIES), p(`${SERVICES} ${PAYMENT}`), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(SERVICES), p(PAYMENT), p(GOVERNING_LAW)] },
  },
  {
    id: 'paragraphs-joined',
    description: 'Two clauses are joined into one, with no word changed.',
    original: { blocks: [p(PARTIES), p(SERVICES), p(PAYMENT), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(`${SERVICES} ${PAYMENT}`), p(GOVERNING_LAW)] },
  },
  {
    id: 'empty-paragraph-added',
    description: 'An empty line is added between two clauses.',
    original: { blocks: [p(PARTIES), p(SERVICES), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(SERVICES), p(''), p(GOVERNING_LAW)] },
  },
  {
    id: 'empty-paragraph-removed',
    description: 'An empty line between two clauses is removed.',
    original: { blocks: [p(PARTIES), p(SERVICES), p(''), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(SERVICES), p(GOVERNING_LAW)] },
  },
  {
    id: 'empty-table-row-added',
    description: 'An empty row is added to a table.',
    original: { blocks: [p(PARTIES), { kind: 'table', rows: FEE_TABLE }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'table', rows: [FEE_TABLE[0]!, FEE_TABLE[1]!, ['', ''], FEE_TABLE[2]!] }, p(GOVERNING_LAW)] },
  },
  {
    id: 'empty-table-row-removed',
    description: 'An empty row is removed from a table.',
    original: { blocks: [p(PARTIES), { kind: 'table', rows: [FEE_TABLE[0]!, FEE_TABLE[1]!, ['', ''], FEE_TABLE[2]!] }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'table', rows: FEE_TABLE }, p(GOVERNING_LAW)] },
  },
  {
    id: 'table-inserted',
    description: 'A whole table is added.',
    original: { blocks: [p(PARTIES), p(PAYMENT), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(PAYMENT), { kind: 'table', rows: FEE_TABLE }, p(GOVERNING_LAW)] },
  },
  {
    id: 'table-deleted',
    description: 'A whole table is removed.',
    original: { blocks: [p(PARTIES), p(PAYMENT), { kind: 'table', rows: FEE_TABLE }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(PAYMENT), p(GOVERNING_LAW)] },
  },
  {
    id: 'cell-last-paragraph-deleted',
    description: 'The last paragraph inside a table cell is removed.',
    original: { blocks: [p(PARTIES), { kind: 'table', rows: [['Service', 'Notes'], ['Hosting', 'Includes backups.\nExcludes migration.']] }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'table', rows: [['Service', 'Notes'], ['Hosting', 'Includes backups.']] }, p(GOVERNING_LAW)] },
  },
  {
    id: 'cell-paragraph-added-at-end',
    description: 'A paragraph is added at the end of a table cell.',
    original: { blocks: [p(PARTIES), { kind: 'table', rows: [['Service', 'Notes'], ['Hosting', 'Includes backups.']] }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'table', rows: [['Service', 'Notes'], ['Hosting', 'Includes backups.\nExcludes migration.']] }, p(GOVERNING_LAW)] },
  },
  {
    id: 'style-changed-with-word-deleted',
    description: 'A paragraph is turned into a heading (a bold style) and loses a word.',
    original: { blocks: [p(PARTIES), p('Governing law and jurisdiction of the courts'), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), { kind: 'heading', text: 'Governing law and jurisdiction' }, p(GOVERNING_LAW)] },
  },
  {
    id: 'heading-made-plain-with-word-deleted',
    description: 'A heading becomes an ordinary paragraph and loses a word.',
    original: { blocks: [p(PARTIES), { kind: 'heading', text: 'Governing law and jurisdiction of the courts' }, p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p('Governing law and jurisdiction'), p(GOVERNING_LAW)] },
  },
  {
    id: 'numbered-clauses-merged',
    description: 'Two automatically numbered clauses are merged into one.',
    original: { blocks: [p(PARTIES), p(LIST_INTRO), numbered(LIST[0]!), numbered(LIST[1]!), numbered(LIST[2]!), p(GOVERNING_LAW)] },
    modified: { blocks: [p(PARTIES), p(LIST_INTRO), numbered(`${LIST[0]!} ${LIST[1]!}`), numbered(LIST[2]!), p(GOVERNING_LAW)] },
  },
];

/** Every generated pair: the plan's nine plus the extras. */
export const ALL_PAIR_SPECS: PairSpec[] = [...PAIR_SPECS, ...EXTRA_PAIR_SPECS];

// ---------------------------------------------------------------------------
// Building the .docx files
// ---------------------------------------------------------------------------

const NUMBERING_REFERENCE = 'clause-list';

function renderBlock(block: Block): Paragraph | Table | Textbox {
  switch (block.kind) {
    case 'p':
      return new Paragraph({ children: [new TextRun(block.text)] });
    case 'rich':
      return new Paragraph({
        children: block.runs.map(
          (run) =>
            new TextRun({
              text: run.text,
              bold: run.bold,
              italics: run.italic,
              underline: run.underline ? { type: UnderlineType.SINGLE } : undefined,
              allCaps: run.allCaps,
            }),
        ),
      });
    case 'heading':
      return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(block.text)] });
    case 'endnoted':
      return new Paragraph({ children: [new TextRun(block.text), new EndnoteReferenceRun(block.endnoteId)] });
    case 'commented':
      return new Paragraph({
        children: [
          new TextRun(block.before),
          new CommentRangeStart(block.commentId),
          new TextRun(block.anchored),
          new CommentRangeEnd(block.commentId),
          new TextRun({ children: [new CommentReference(block.commentId)] }),
          new TextRun(block.after),
        ],
      });
    case 'linked':
      return new Paragraph({
        children: [new TextRun(block.before), new ExternalHyperlink({ link: block.url, children: [new TextRun(block.linkText)] }), new TextRun(block.after)],
      });
    case 'textbox':
      return new Textbox({
        alignment: 'left',
        style: { width: '300pt', height: '60pt' },
        children: block.lines.map((line) => new Paragraph({ children: [new TextRun(line)] })),
      });
    case 'numbered':
      return new Paragraph({
        children: [new TextRun(block.text)],
        numbering: { reference: NUMBERING_REFERENCE, level: 0 },
      });
    case 'footnoted':
      return new Paragraph({ children: [new TextRun(block.text), new FootnoteReferenceRun(block.footnoteId)] });
    case 'table':
      return new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: block.rows.map(
          (cells) =>
            new TableRow({
              children: cells.map(
                // A line break in the cell's text starts a new paragraph within the cell.
                (text) => new TableCell({ children: text.split('\n').map((line) => new Paragraph({ children: [new TextRun(line)] })) }),
              ),
            }),
        ),
      });
  }
}

export async function buildDocx(spec: DocSpec): Promise<Uint8Array> {
  const footnotes: Record<number, { children: Paragraph[] }> = {};
  for (const [id, text] of Object.entries(spec.footnotes ?? {})) {
    footnotes[Number(id)] = { children: [new Paragraph({ children: [new TextRun(text)] })] };
  }
  const endnotes: Record<number, { children: Paragraph[] }> = {};
  for (const [id, text] of Object.entries(spec.endnotes ?? {})) {
    endnotes[Number(id)] = { children: [new Paragraph({ children: [new TextRun(text)] })] };
  }
  const doc = new Document({
    creator: 'Redline test fixtures',
    title: 'Generated test document',
    numbering: {
      config: [
        {
          reference: NUMBERING_REFERENCE,
          levels: [{ level: 0, format: LevelFormat.LOWER_LETTER, text: '(%1)', alignment: AlignmentType.START }],
        },
      ],
    },
    footnotes,
    endnotes,
    comments: spec.comments
      ? {
          children: Object.entries(spec.comments).map(([id, text]) => ({
            id: Number(id),
            author: 'Reviewer',
            date: new Date('2026-01-15T10:00:00Z'),
            children: [new Paragraph({ children: [new TextRun(text)] })],
          })),
        }
      : undefined,
    sections: [
      {
        headers: spec.header
          ? { default: new Header({ children: [new Paragraph({ children: [new TextRun(spec.header)] })] }) }
          : undefined,
        footers: spec.footer
          ? { default: new Footer({ children: [new Paragraph({ children: [new TextRun(spec.footer)] })] }) }
          : undefined,
        children: spec.blocks.map(renderBlock),
      },
    ],
  });
  return new Uint8Array(await Packer.toBuffer(doc));
}

export async function buildPair(spec: PairSpec): Promise<BuiltPair> {
  const [original, modified] = await Promise.all([buildDocx(spec.original), buildDocx(spec.modified)]);
  return { spec, original, modified };
}

export function pairById(id: string): PairSpec {
  const spec = ALL_PAIR_SPECS.find((s) => s.id === id);
  if (spec) return spec;
  // (A pair whose tracked changes are not pinned down: only its two documents are of use.)
  const checkOnly = CHECK_ONLY_PAIRS.find((s) => s.id === id);
  if (!checkOnly) throw new Error(`no test pair called "${id}"`);
  return { ...checkOnly, expected: {} };
}
