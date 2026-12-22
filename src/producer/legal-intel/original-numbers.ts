/**
 * The number that each clause had in the original, where Word counts the clauses itself.
 *
 * If clause 8 is taken out, Word calls the old clause 9 "8" from then on. No one typed that, so the redline does not
 * mark it, and a reference to "clause 9" now leads to another clause. The old numbers are found by counting: every
 * clause that was removed above this one, in the same list, makes its old number one higher, and every clause that was
 * added makes it one lower.
 */
import type { IntelBlock } from './types';

/** One level of a list: the last number it reached now and in the original, and how far the original is ahead. */
interface Level {
  now: number;
  was: number;
  ahead: number;
}
interface List {
  levels: Level[];
  /** How its last paragraph looks, and whether plain words stood below it: a clause has them, an item of a list has not. */
  look?: string;
  body: boolean;
}

interface Mark {
  /** Lists with different marks are different lists: "4.", "Article 4", "(a)", "(i)". */
  key: string;
  values: number[];
  /** The same mark with other numbers. */
  write: (values: number[]) => string;
  /** "(a)" or "(1)": an item, whose list ends where the next clause begins. */
  item: boolean;
}

const ROMANS: [number, string][] = [[100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
function toRoman(n: number): string {
  let out = '';
  for (const [value, sign] of ROMANS) for (; n >= value; n -= value) out += sign;
  return out;
}
function fromRoman(text: string): number {
  let n = 0;
  let rest = text;
  for (const [value, sign] of ROMANS) for (; rest.startsWith(sign); rest = rest.slice(sign.length)) n += value;
  return rest || toRoman(n) !== text ? 0 : n;
}
/** a, b ... z, aa, bb: as Word counts on. */
const toLetter = (n: number): string => String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.ceil(n / 26));
const fromLetter = (text: string): number => (new Set(text).size === 1 ? (text.length - 1) * 26 + text.charCodeAt(0) - 96 : 0);

const isNew = (spans: IntelBlock['spans']): boolean => spans.every((span) => span.op === 'insert' || span.op === 'move_to');

/** Lists of clauses. "2.1" belongs to whichever of these has reached 2. */
const CLAUSES = ['', 'article', 'section', 'clause'];

function readMark(text: string, reached: (key: string) => number): Mark | undefined {
  const digits = /^(\D*?)(\d+(?:\.\d+)*)(\D*)$/.exec(text);
  if (digits) {
    const [, before, number, end] = digits as unknown as [string, string, string, string];
    const parts = number.split('.');
    const word = before.trim().toLowerCase();
    const item = parts.length === 1 && (/^[([]$/.test(word) || (!word && /^[)\]]/.test(end)));
    // "1.01" keeps its nought.
    const write = (values: number[]): string => before + values.map((n, i) => (parts[i]!.startsWith('0') ? String(n).padStart(parts[i]!.length, '0') : String(n))).join('.') + end;
    return { key: item ? `${word}1${end.trim()}` : word, values: parts.map(Number), write, item };
  }
  const signs = /^((?:[A-Za-z]+\s+)?[([]?)([A-Za-z]{1,6})([.)\]:]*)$/.exec(text);
  if (!signs) return undefined;
  const [, before, sign, end] = signs as unknown as [string, string, string, string];
  const lower = sign.toLowerCase();
  if (sign !== lower && sign !== sign.toUpperCase()) return undefined;
  const word = before.trim().toLowerCase();
  const shape = `${word}|${sign === lower ? 'a' : 'A'}|${end}`;
  const roman = fromRoman(lower);
  const letter = fromLetter(lower);
  const isWord = /^[a-z]/.test(word);
  // "(i)" is the ninth item after (h), and otherwise the first of a list of its own. "(c)" is never a hundred.
  const isRoman = roman > 0 && (isWord ? word !== 'schedule' && word !== 'exhibit' && word !== 'annex' : !(letter && (/^[cdlm]$/.test(lower) || reached(`${shape}|letter`) === letter - 1)));
  if (!isRoman && !letter) return undefined;
  const cased = (made: string): string => before + (sign === lower ? made : made.toUpperCase()) + end;
  return isRoman
    ? { key: isWord ? word : `${shape}|roman`, values: [roman], write: ([n]) => cased(toRoman(n!)), item: !isWord }
    : { key: isWord ? word : `${shape}|letter`, values: [letter], write: ([n]) => cased(toLetter(n!)), item: !isWord };
}

export function withOriginalNumbers(blocks: readonly IntelBlock[]): IntelBlock[] {
  /** The lists that are open under each kind of mark. A list inside a clause stands after the list of the clauses. */
  const lists = new Map<string, List[]>();
  /** The kinds of items that are open, outermost first. */
  let items: string[] = [];
  const counts = (block: IntelBlock | undefined): boolean => !!block?.spans.some((span) => span.isAutoNumber || span.isOldNumber);
  const inText = (block: IntelBlock): boolean => block.kind !== 'running' && block.kind !== 'contents' && block.kind !== 'footnote';

  return blocks.map((block, position) => {
    const mark = inText(block) ? block.spans.find((span) => (span.isAutoNumber || span.isOldNumber) && span.text.trim()) : undefined;
    if (!mark) return block;
    const removed = !!mark.isOldNumber;
    const side = removed ? 'was' : 'now';
    const read = readMark(mark.text.trim(), (key) => lists.get(key)?.at(-1)?.levels[0]?.[side] ?? 0);
    if (!read) return block;
    const { values } = read;
    const depth = values.length - 1;
    const own = values[depth]!;
    const words = block.spans.filter((span) => !span.isAutoNumber && !span.isOldNumber && span.text.trim());
    // The second half of a clause that was split has old words and a new number.
    const before = blocks.slice(0, position).reverse().find(inText);
    const added = !removed && words.length > 0 && (isNew(words) || (!!before?.breakAdded && !isNew(before.spans.filter((span) => !span.isAutoNumber && span.text.trim()))));
    const body = !counts(blocks.slice(position + 1).find((next) => inText(next) && next.spans.some((span) => span.text.trim())));

    // A new clause ends the lists of items in the clause before it, and "(b)" ends the "(i), (ii)" under "(a)".
    if (!read.item) {
      for (const key of items) lists.delete(key);
      items = [];
      if (read.key === 'article') lists.delete('');
    } else {
      const at = items.indexOf(read.key);
      for (const key of at < 0 ? [] : items.slice(at + 1)) lists.delete(key);
      items = at < 0 ? [...items, read.key] : items.slice(0, at + 1);
    }

    let key = read.key;
    if (depth > 0) {
      const holds = (one: string): boolean => lists.get(one)?.at(-1)?.levels[0]?.[side] === values[0];
      key = [read.key, ...CLAUSES].find(holds) ?? key;
    }
    const open = lists.get(key) ?? [];
    lists.set(key, open);
    let list = open.at(-1);
    if (depth === 0) {
      const last = list?.levels[0];
      if (!last || (own === 1 && last[side] >= 1)) list = undefined;
      else {
        // Where a list in the clause has ended, the clauses go on. The number alone may fit both.
        const fits = open.filter((one) => one.levels[0]?.[side] === own - 1);
        if (fits.length) {
          const inner = fits.at(-1)!;
          const outer = fits[fits.length - 2];
          const goesOut = inner === list && outer && ((outer.look !== inner.look && outer.look === block.look) || (outer.look === inner.look && outer.body && !inner.body && body));
          list = goesOut ? outer : inner;
          open.length = open.indexOf(list!) + 1;
        }
      }
    }
    if (!list) open.push((list = { levels: [], body }));
    if (depth === 0) {
      list.look = block.look;
      list.body = body;
    }

    const { levels } = list;
    for (let i = 0; i < depth; i++) {
      if (levels[i] && (removed || levels[i]!.now === values[i])) continue;
      // "3.1" where 3 itself was never seen.
      const ahead = levels[i]?.ahead ?? 0;
      levels[i] = { now: removed ? 0 : values[i]!, was: values[i]! + (removed ? 0 : ahead), ahead };
      levels.length = i + 1;
    }
    const first = !levels[depth];
    const level = (levels[depth] ??= { now: 0, was: 0, ahead: 0 });
    // Where only a heading went, the clauses under it run on under the one before: 10.1 is 9.4 now. And the other way about
    // where only a heading was put in.
    const below = levels[depth + 1];
    levels.length = depth + 1;
    if (below && removed) levels.push({ now: below.now, was: 0, ahead: -below.now });
    if (below && added) levels.push({ now: 0, was: below.was, ahead: below.was });
    const written = (op: Partial<IntelBlock['spans'][number]>): IntelBlock => ({ ...block, spans: block.spans.map((span) => (span === mark ? { ...span, ...op } : span)) });

    if (removed) {
      // A list may begin at another number than 1.
      if (first && own > 1) level.now = level.was = own - 1;
      level.ahead += 1;
      level.was += 1;
      return level.was === own ? block : written({ originalText: mark.text.replace(mark.text.trim(), read.write([...levels.slice(0, depth).map((one) => one.was), level.was])) });
    }
    level.now = own;
    if (added) {
      level.ahead -= 1;
      return written({ op: 'insert' });
    }
    level.was = own + level.ahead;
    const was = levels.map((one) => one.was);
    if (was.some((n) => n < 1) || was.join('.') === values.join('.')) return block;
    return written({ originalText: mark.text.replace(mark.text.trim(), read.write(was)) });
  });
}
