/**
 * The list of changes, read from the redline that is on the screen.
 *
 * Nothing is interpreted and no AI is used: a change is named by its own words, placed by its page and by the nearest
 * heading above it, and shown with the sentence around it before ("was") and after ("now").
 */
import { contentOf } from './redline-view';

export type ChangeKind = 'inserted' | 'deleted' | 'moved' | 'formatting';
export interface Piece { text: string; changed: boolean }
export interface Change {
  /** Its number, from 1, in reading order: the same number as `data-chg` on the page. */
  n: number;
  kind: ChangeKind;
  page: number;
  /** The words that changed, on one line. */
  words: string;
  /** The nearest heading above it, if there is one. */
  heading: string;
  was: Piece[];
  now: Piece[];
}

const BLOCKS = 'p, li, td, th, h1, h2, h3, h4, h5, h6, pre, blockquote';
/** What the redline says beside the words of the document: "¶ break removed". It is not part of any clause. */
const SIGN = '[class*="RedlineParagraphSign"]';
const squash = (text: string): string => text.replace(/\s+/g, ' ');
const pageOf = (element: Element): number => Number(element.closest<HTMLElement>('.page-box')?.dataset.page ?? 0);

/** A short line that stands above others: a real heading, or a numbered, bold or all-capitals line without a full stop. */
function headingOf(block: Element): string {
  const text = piecesOf(block, 0, '[class*="RedlineOldNumber"]').map((piece) => piece.text).join('').trim();
  if (!text || text.length > 90) return '';
  if (/^H[1-6]$/.test(block.tagName)) return text;
  if (/[.;:,]$/.test(text) || text.split(' ').length > 12) return '';
  if (/^(\(?[0-9]+[.)]?([0-9]+[.)]?)*|[A-Z][.)]|[IVX]+\.|Article|Section|Schedule|Exhibit)\s+\S/.test(text) && text.split(' ').length <= 9) return text;
  if (text === text.toUpperCase() && /[A-Z]{3}/.test(text)) return text;
  const words = Array.from(block.querySelectorAll('span, b, strong')).find((run) => (run.textContent ?? '').trim().length > 3) ?? block;
  return Number(getComputedStyle(words).fontWeight) >= 600 ? text : '';
}

/** The text of a block as pieces, leaving out the marks of one side; `n` is the change being told about. */
function piecesOf(block: Element, n: number, leaveOut: string): Piece[] {
  const pieces: Piece[] = [];
  let numbered = false;
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const parent = node.parentElement!;
    const changed = parent.closest<HTMLElement>('[data-chg]')?.dataset.chg === String(n);
    const missing = !!parent.closest(leaveOut);
    if (missing && !changed) continue;
    if (!changed && parent.closest(SIGN)) continue;
    // Words that are not on this side leave an empty piece: it says where they would stand.
    let text = missing ? '' : squash(node.nodeValue ?? '');
    const last = pieces[pieces.length - 1];
    // A number that Word counts itself stands apart from its clause on the page, but not in the text: "2.1The Customer".
    const number = !!parent.closest('[data-list-marker]');
    if (numbered && !number && text && last && !last.text.endsWith(' ')) text = ` ${text}`;
    if (text) numbered = number;
    if (last && last.changed === changed) last.text = squash(last.text + text);
    else if (text || missing) pieces.push({ text, changed });
  }
  return pieces;
}

/** Keep the change and some words on either side of it. */
function around(pieces: Piece[], from: number, words = 12): Piece[] {
  const before = pieces.slice(0, from).map((p) => p.text).join('').split(' ');
  const rest = pieces.slice(from);
  const out: Piece[] = [];
  const lead = before.slice(-words).join(' ');
  if (lead.trim()) out.push({ text: (before.length > words ? '… ' : '') + lead, changed: false });
  let left = words;
  for (const piece of rest) {
    if (piece.changed) {
      const all = piece.text.split(' ');
      out.push(all.length > 60 ? { text: `${all.slice(0, 60).join(' ')} …`, changed: true } : piece);
    } else {
      const some = piece.text.split(' ');
      out.push({ text: some.length > left ? `${some.slice(0, left).join(' ')} …` : piece.text, changed: false });
      left -= some.length;
      if (left <= 0) break;
    }
  }
  return out;
}

export function readChanges(doc: HTMLElement, total: number): Change[] {
  const root = contentOf(doc);
  const marks = new Map<number, HTMLElement[]>();
  const headings = new Map<Element, string>();
  let heading = '';
  // One walk through the pages, in reading order: the last heading passed, and the marks of each change.
  for (const element of Array.from(root.querySelectorAll<HTMLElement>(`:is(${BLOCKS}), [data-chg]`))) {
    if (element.matches(BLOCKS) && !element.closest('.rl-cover, .page-header, .page-footer')) heading = headingOf(element) || heading;
    const n = Number(element.dataset.chg);
    if (!n) continue;
    headings.set(element, heading);
    marks.set(n, [...(marks.get(n) ?? []), element]);
  }

  const changes: Change[] = [];
  for (let n = 1; n <= total; n++) {
    const parts = marks.get(n);
    const first = parts?.[0];
    if (!parts || !first) continue;
    const page = pageOf(first);
    // A header's change is repeated on every page it runs on, and its words with it: the first page's are enough.
    const here = parts.filter((part) => pageOf(part) === page || part.matches('.rl-mvf, .rl-mvt'));
    const from = parts.find((part) => part.matches('.rl-mvf'));
    const dest = parts.find((part) => part.matches('.rl-mvt'));
    const kind: ChangeKind = from || dest ? 'moved' : first.matches('.rl-ins') ? 'inserted' : first.matches('.rl-del') ? 'deleted' : 'formatting';
    const side = kind === 'moved' && dest ? here.filter((part) => part.matches('.rl-mvt')) : here;
    const words = squash(side.map((part) => part.textContent ?? '').join(' ')).trim();
    const place = (part: Element | undefined): Piece[] =>
      part ? [{ text: `Page ${pageOf(part)}${headings.get(part) ? `, under “${headings.get(part)}”` : ''}`, changed: false }] : [{ text: 'Not marked in this document', changed: false }];
    let was: Piece[] = [];
    let now: Piece[] = [];
    if (kind === 'moved') {
      was = place(from);
      now = place(dest);
    } else {
      const block = first.closest(BLOCKS) ?? first;
      const sideOf = (leaveOut: string): Piece[] => {
        const pieces = piecesOf(block, n, leaveOut);
        const at = pieces.findIndex((piece) => piece.changed);
        // Nothing but the change: the whole paragraph is new, or gone.
        return pieces.some((piece) => piece.text.trim()) ? around(pieces, Math.max(0, at)).filter((piece) => piece.text) : [];
      };
      // A break that came or went is said once, on the side of the new version.
      was = sideOf(`.rl-ins, .rl-mvt, ${SIGN}`);
      now = sideOf('.rl-del, .rl-mvf');
    }
    changes.push({ n, kind, page, words, heading: headings.get(first) ?? '', was, now });
  }
  return changes;
}
