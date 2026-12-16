/**
 * The document's fonts, for the viewer.
 *
 * A Word file names its fonts; it does not carry them. Where the reader's computer has the font, the browser
 * uses it. Where it does not, the browser would fall back on whatever it likes, often a much wider face, and
 * the pages would break in other places. So for the fonts Word documents usually ask for, an open font with the
 * same measurements is fetched from this site and used under the document's own name for it: the same stand-ins
 * the PDF is made with (src/common/font-stand-ins.ts).
 *
 * Nothing is fetched for a font the computer has, or for a font the document does not use; and a font file is
 * the only thing asked for, from this site alone.
 */
import { standInFor } from '../common/font-stand-ins';

interface Face {
  file: string;
  weight: string;
  style: 'normal' | 'italic';
}
const four = (stem: string): Face[] => [
  { file: `${stem}-Regular`, weight: '400', style: 'normal' },
  { file: `${stem}-Bold`, weight: '700', style: 'normal' },
  { file: `${stem}-Italic`, weight: '400', style: 'italic' },
  { file: `${stem}-BoldItalic`, weight: '700', style: 'italic' },
];
/** The files of each stand-in, under /fonts/standins/. (There is no open file here for Liberation Sans Narrow: Arial Narrow is left to the browser.) */
const FILES: Record<string, Face[]> = {
  'Liberation Sans': four('LiberationSans'),
  'Liberation Serif': four('LiberationSerif'),
  'Liberation Mono': four('LiberationMono'),
  Carlito: four('Carlito'),
  Caladea: four('Caladea'),
  // One file holds every weight from regular to bold.
  Gelasio: [
    { file: 'Gelasio', weight: '400 700', style: 'normal' },
    { file: 'Gelasio-Italic', weight: '400 700', style: 'italic' },
  ],
};

/** A font name as it may safely be written into a font source. */
const PLAIN_NAME = /^[A-Za-z0-9][A-Za-z0-9 ._-]{0,60}$/;

/** Whether this computer has the font itself. (A source that is only `local(…)` loads if it does and fails if it does not.) */
async function installed(family: string): Promise<boolean> {
  try {
    await new FontFace('redline-probe', `local("${family}")`).load();
    return true;
  } catch {
    return false;
  }
}

const provided = new Map<string, Promise<void>>();

/**
 * Make the fonts a document names available to the page. For each one this computer lacks and that has a
 * stand-in, the stand-in is registered under the document's name for it; its files are fetched only if text
 * is set in it. Resolves when every name has been dealt with.
 */
export function provideFonts(families: string[]): Promise<void> {
  const each = families.map((family) => {
    const key = family.trim().toLowerCase();
    let done = provided.get(key);
    if (!done) {
      done = (async () => {
        const trimmed = family.trim();
        const faces = FILES[standInFor(trimmed) ?? trimmed];
        if (!faces || !PLAIN_NAME.test(trimmed) || (await installed(trimmed))) return;
        for (const face of faces) {
          document.fonts.add(new FontFace(trimmed, `url("/fonts/standins/${face.file}.woff2") format("woff2")`, { weight: face.weight, style: face.style }));
        }
      })();
      provided.set(key, done);
    }
    return done;
  });
  return Promise.all(each).then(() => undefined);
}

/**
 * Wait until the fonts the page now needs have arrived (or have failed: the browser then falls back, and the
 * redline is still shown). Text must already be in the page, laid out, for the browser to know what it needs.
 */
export async function fontsSettled(touch: () => void, patienceMs = 8000): Promise<void> {
  const patience = new Promise<void>((resolve) => setTimeout(resolve, patienceMs));
  // A font that arrives can send the browser to a second one (bold, italic): look again until nothing is on its way.
  for (let round = 0; round < 4; round++) {
    touch();
    if (document.fonts.status !== 'loading') return;
    await Promise.race([document.fonts.ready, patience]);
  }
}
