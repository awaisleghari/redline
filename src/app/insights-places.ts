/**
 * Where a finding stands in the redline on the screen. A finding carries the words around it; those lead to one clause,
 * where the term or the number alone ("30 days") would lead to the first clause that happens to hold it.
 */
import type { JumpTarget } from '../producer/legal-intel';

export interface PlacedBlock {
  part: HTMLElement;
  page: number;
  /** Its words as they are now, as they were, and all together; letters and figures only. */
  words: string[];
}

const BLOCKS = 'p, h1, h2, h3, h4, h5, h6, li, tr, blockquote';
/** Spaces, the marks between table cells and the dots of a shortened passage say nothing about the place. */
export const bare = (text: string): string => text.normalize('NFKC').toLowerCase().replace(/[^\p{L}\p{N}%$€£¥]+/gu, '');

export const pageOf = (part: Element): number => Number(part.closest<HTMLElement>('.page-box')?.dataset.page) || 0;

export function indexBlocks(root: ParentNode): PlacedBlock[] {
  const without = (part: Element, marks: string): string => {
    const copy = part.cloneNode(true) as Element;
    for (const mark of Array.from(copy.querySelectorAll(marks))) mark.remove();
    return bare(copy.textContent ?? '');
  };
  return Array.from(root.querySelectorAll<HTMLElement>(BLOCKS))
    .filter((part) => part.closest('.page-box') && !part.closest('.rl-cover, [data-legend]'))
    .map((part) => {
      const all = bare(part.textContent ?? '');
      const marked = part.querySelector('.rl-ins, .rl-del, .rl-mvf, .rl-mvt, .docx-RedlineOldNumber');
      return { part, page: pageOf(part), words: marked ? [without(part, '.rl-del, .rl-mvf, [class*="RedlineOldNumber"]'), without(part, '.rl-ins, .rl-mvt'), all] : [all] };
    })
    .filter((block) => block.words.some(Boolean));
}

/** The part of the redline a finding is about: its change, or the clause that holds the words around it. */
export function locate(blocks: readonly PlacedBlock[], target: JumpTarget, around: string): HTMLElement | undefined {
  if (target.stopId !== undefined) {
    for (const { part } of blocks) {
      const mark = part.querySelector<HTMLElement>(`[data-chg="${target.stopId}"]`);
      if (mark) return mark;
      if (part.dataset.chg === String(target.stopId)) return part;
    }
  }
  const all = bare(around);
  const term = bare(target.highlightText ?? '');
  if (!all && !term) return undefined;
  // The clause may be split between two pages, so that neither half holds the whole passage: then a shorter one round the term.
  const at = term ? all.indexOf(term) : -1;
  const near = at < 0 ? '' : all.slice(Math.max(0, at - 24), at + term.length + 24);
  for (const passage of [all, near]) {
    if (!passage) continue;
    const found = blocks.filter((block) => block.words.some((words) => words.includes(passage)));
    if (!found.length) continue;
    // Of a row and the paragraph in it, the inner one; of the same words on two pages, the one the finding names.
    const inner = found.filter((one) => !found.some((other) => other !== one && one.part.contains(other.part)));
    return (inner.find((one) => one.page === target.page) ?? inner[0]!).part;
  }
  return undefined;
}
