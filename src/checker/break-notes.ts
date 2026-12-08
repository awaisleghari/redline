/**
 * Paragraph break notes in a static redline: the space beside the break (owner's decision, 2026-12-08).
 *
 * Where a change consists of paragraph marks alone (a clause divided in two, two joined), the static redline says
 * so with a note in words and marks nothing as inserted or deleted. Dividing a clause usually also removes the
 * space that stood between the two sentences, and joining two adds one. The redline leaves that space out: the
 * note stands for it.
 *
 * So in the reading where a noted break is joined (the original, for a break that was added; the modified
 * document, for one that was removed) the upload may hold ordinary spaces, at exactly the place of the join,
 * that the redline does not. This lines the two up: at each such place, and nowhere else, the upload's spaces
 * beyond those the redline has there are taken out before the two are compared.
 *
 * What this excuses is a number of ordinary spaces (U+0020) at the place of a paragraph break that a note
 * declares, and nothing more: no other character, and no space anywhere else. That the break itself came or went
 * as the note says is verified by the comparison that follows, paragraph for paragraph.
 */
import type { Para, Story } from './stories';

/** A paragraph without `count` characters from `at` on: its text, their details, and the links that covered them. */
function without(paragraph: Para, at: number, count: number): Para {
  const moved = (index: number): number => (index <= at ? index : Math.max(at, index - count));
  const links = paragraph.links?.map((span) => ({ ...span, start: moved(span.start), end: moved(span.end) })).filter((span) => span.end > span.start);
  const result: Para = { ...paragraph, text: paragraph.text.slice(0, at) + paragraph.text.slice(at + count), meta: paragraph.meta.slice(0, at) + paragraph.meta.slice(at + count) };
  if (links && links.length > 0) result.links = links;
  else delete result.links;
  return result;
}

/** How many ordinary spaces stand in `text` from `from` on, going forwards (step 1) or backwards from just before it (step -1). */
function spaces(text: string, from: number, step: 1 | -1): number {
  let count = 0;
  for (let i = step === 1 ? from : from - 1; text[i] === ' '; i += step) count++;
  return count;
}

/**
 * The upload's reading (`source`), lined up with the redline's (`output`) at the places where the redline joins a
 * paragraph break that a note stands for. Stories are paired by key and paragraphs by position, as the
 * comparison pairs them.
 */
export function foldSpacesAtNotedBreaks(source: Story[], output: Story[]): Story[] {
  if (!output.some((story) => story.details.some((entry) => entry.joins))) return source;
  return source.map((story) => {
    const redline = output.find((candidate) => candidate.key === story.key);
    if (!redline || !redline.details.some((entry) => entry.joins)) return story;
    const details = story.details.map((paragraph, index) => {
      const shown = redline.details[index];
      if (!shown?.joins || paragraph.meta.length !== paragraph.text.length) return paragraph;
      let result = paragraph;
      // Each join in turn: up to it, the two texts stand character for character (or they differ, and the comparison will say so).
      for (const join of shown.joins) {
        const before = spaces(shown.text, join, -1);
        const here = before + spaces(shown.text, join, 1);
        const there = spaces(result.text, join - before, 1);
        if (there > here) result = without(result, join, there - here);
      }
      return result;
    });
    return { ...story, details, paragraphs: details.map((entry) => entry.text) };
  });
}
