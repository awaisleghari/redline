/**
 * Stage 9 (revised): the one thing the Checker lets pass at a paragraph break that a note stands for, which is
 * ordinary spaces at exactly the place of the break. These tests pin down how little that is.
 */
import { describe, expect, it } from 'vitest';
import { foldSpacesAtNotedBreaks } from '../../src/checker/break-notes';
import type { Para, Story } from '../../src/checker/stories';

const para = (text: string, more: Partial<Para> = {}): Para => ({ text, meta: 'n'.repeat(text.length), number: '', oldNumber: '', removed: false, listed: false, bullet: '', ...more });
const story = (key: string, details: Para[]): Story => ({ key, kind: 'body', label: key, paragraphs: details.map((entry) => entry.text), details }) as Story;
/** The redline's reading of a paragraph in which a noted break is joined after `first`. */
const joined = (first: string, second: string): Para => para(first + second, { joins: [first.length] });
const fold = (upload: string, redline: Para): string => foldSpacesAtNotedBreaks([story('body', [para(upload)])], [story('body', [redline])])[0]!.paragraphs[0]!;

describe('ordinary spaces at a paragraph break that a note stands for', () => {
  it('a redline with no such break leaves the reading of the upload exactly as it is', () => {
    const upload = [story('body', [para('One.  Two.')])];
    expect(foldSpacesAtNotedBreaks(upload, [story('body', [para('One. Two.')])])).toBe(upload);
  });

  it('the space the upload has at the join, and the redline leaves out, is taken out of the upload: one space, or several', () => {
    expect(fold('First. Second.', joined('First.', 'Second.'))).toBe('First.Second.');
    expect(fold('First.   Second.', joined('First.', 'Second.'))).toBe('First.Second.');
  });

  it('spaces the redline shows at the join are kept: only those beyond them go', () => {
    // The redline shows one space before the break (the line ended in one), or one after it.
    expect(fold('First.  Second.', joined('First. ', 'Second.'))).toBe('First. Second.');
    expect(fold('First.  Second.', joined('First.', ' Second.'))).toBe('First. Second.');
    expect(fold('First. Second.', joined('First. ', 'Second.'))).toBe('First. Second.');
    // The redline shows more spaces than the upload has: nothing is added, and the comparison will say the two differ.
    expect(fold('First. Second.', joined('First.  ', 'Second.'))).toBe('First. Second.');
  });

  it('nothing but ordinary spaces is taken out: not a non-breaking space, not a tab, not a letter', () => {
    for (const upload of ['First. Second.', 'First.\tSecond.', 'First.xSecond.', 'First.Second.']) expect(fold(upload, joined('First.', 'Second.'))).toBe(upload);
    // An ordinary space and then a non-breaking one: the ordinary one goes, the other stays to be compared.
    expect(fold('First.  Second.', joined('First.', 'Second.'))).toBe('First. Second.');
  });

  it('a space anywhere else is not touched, however near', () => {
    // One character before the join, one after, and at the two ends.
    expect(fold('First . Second.', joined('First.', 'Second.'))).toBe('First . Second.');
    expect(fold('First.S econd.', joined('First.', 'Second.'))).toBe('First.S econd.');
    expect(fold(' First.Second. ', joined('First.', 'Second.'))).toBe(' First.Second. ');
    // Where the wording before the join differs, the place is not the same place: whatever is done there, the two still differ.
    expect(fold('Fir st. Second.', joined('First.', 'Second.'))).not.toBe('First.Second.');
  });

  it('two joined breaks in one paragraph are each lined up', () => {
    const redline = para('One.Two.Three.', { joins: [4, 8] });
    expect(fold('One. Two. Three.', redline)).toBe('One.Two.Three.');
    expect(fold('One.Two.  Three.', redline)).toBe('One.Two.Three.');
    expect(fold('One. Two.Three.', redline)).toBe('One.Two.Three.');
  });

  it('the details of the characters, and the links, move with the text', () => {
    const upload = para('First. Second.', { meta: 'abcdefghijklmn', links: [{ start: 0, end: 7, target: 'a' }, { start: 6, end: 7, target: 'gone' }, { start: 7, end: 14, target: 'b' }] } as Partial<Para>);
    const [result] = foldSpacesAtNotedBreaks([story('body', [upload])], [story('body', [joined('First.', 'Second.')])]);
    const lined = result!.details[0]!;
    expect(lined.text).toBe('First.Second.');
    expect(lined.meta).toBe('abcdefhijklmn');
    expect(lined.links?.map((span) => [span.start, span.end])).toEqual([[0, 6], [6, 13]]);
    // (The upload's own reading is not changed in place.)
    expect(upload.text).toBe('First. Second.');
  });

  it('paragraphs are paired as the comparison pairs them: the same story, the same place in it', () => {
    const upload = [story('body', [para('Kept.'), para('First. Second.')]), story('footnote 1', [para('First. Second.')])];
    const redline = [story('body', [para('Kept.'), joined('First.', 'Second.')]), story('footnote 1', [para('First. Second.')])];
    const result = foldSpacesAtNotedBreaks(upload, redline);
    expect(result.map((entry) => entry.paragraphs)).toEqual([['Kept.', 'First.Second.'], ['First. Second.']]);
    // A join in a paragraph of the redline that the upload has no counterpart for changes nothing.
    expect(foldSpacesAtNotedBreaks([story('body', [para('Kept.')])], redline)[0]!.paragraphs).toEqual(['Kept.']);
  });
});
