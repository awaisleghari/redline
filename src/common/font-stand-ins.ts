/**
 * Open fonts that stand in for the fonts Word documents usually ask for (owner's decision, 2 December 2026: open
 * fonts only, with look-alikes named by us). Each stand-in has measurements close to the font it stands for, so a
 * line holds the same words and a page the same lines, or nearly.
 *
 * Used in two places, which must agree: the copy of the redline sent to the PDF converter names these fonts
 * (src/producer/print-copy.ts; the converter's image has them, pdf-container/Dockerfile), and the viewer fetches
 * them from this site when the reader's computer lacks the document's font (src/app/fonts.ts).
 */
const SERIF = 'Gelasio';
const SANS = 'Liberation Sans';
const MONO = 'Liberation Mono';
const STAND_INS: Record<string, string> = {
  // Metric twins.
  arial: SANS, helvetica: SANS, 'times new roman': 'Liberation Serif', times: 'Liberation Serif', 'courier new': MONO, courier: MONO,
  calibri: 'Carlito', cambria: 'Caladea', georgia: SERIF,
  // Serif faces of about Georgia's width.
  'lucida bright': SERIF, 'lucida fax': SERIF, 'goudy old style': SERIF, garamond: SERIF, 'book antiqua': SERIF, 'palatino linotype': SERIF, palatino: SERIF,
  century: SERIF, 'century schoolbook': SERIF, 'bookman old style': SERIF, constantia: SERIF, 'baskerville old face': SERIF, perpetua: SERIF, sylfaen: SERIF,
  // Sans-serif faces.
  'lucida sans': SANS, 'lucida sans unicode': SANS, 'lucida grande': SANS, verdana: SANS, tahoma: SANS, 'segoe ui': SANS, 'trebuchet ms': SANS,
  'century gothic': SANS, 'gill sans mt': SANS, 'gill sans': SANS, 'franklin gothic book': SANS, 'franklin gothic medium': SANS, candara: SANS, corbel: SANS,
  'microsoft sans serif': SANS, 'arial narrow': 'Liberation Sans Narrow', 'arial unicode ms': SANS, aptos: SANS,
  // Fixed width.
  consolas: MONO, 'lucida console': MONO, 'lucida sans typewriter': MONO,
};

/** The open font that stands in for the named one, if there is one. */
export function standInFor(font: string): string | undefined {
  const name = font.trim().toLowerCase();
  return Object.hasOwn(STAND_INS, name) ? STAND_INS[name] : undefined;
}
