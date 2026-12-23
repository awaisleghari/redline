/**
 * Producer: repairs a fault in the compare engine's paragraph properties
 * (found on real contracts, Stage 7).
 *
 * Where paragraphs are added and removed next to each other, the engine
 * sometimes gives a paragraph that survives the wrong properties: another
 * paragraph's style or numbering, or none where the modified document has
 * some. Accepting every change must give the modified document, so each
 * paragraph that survives acceptance must carry exactly the properties of the
 * corresponding paragraph of the modified document.
 *
 * The repair, on the engine's main text: the paragraphs that survive acceptance
 * are lined up, in order, with the modified document's paragraphs. Only if
 * there are exactly as many of each are any touched; then each one whose
 * properties differ is given the modified document's (its style, numbering,
 * indents, alignment and the rest). The paragraph mark's own tracked-change
 * flag and formatting, a section break and a record of earlier properties
 * stay as the engine wrote them. The Checker judges the result as always.
 */
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { NS } from '../common/namespaces';

const W = NS.w;
type El = Element;
/** Children of w:pPr that are not the paragraph's own layout properties and are never replaced. */
const KEPT = new Set(['rPr', 'sectPr', 'pPrChange']);

const kids = (e: El, name?: string): El[] => {
  const out: El[] = [];
  for (let n = e.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && (!name || ((n as El).namespaceURI === W && (n as El).localName === name))) out.push(n as El);
  return out;
};
const isW = (n: Node | null, name: string): n is El => !!n && n.nodeType === 1 && (n as El).namespaceURI === W && (n as El).localName === name;
const has = (owner: El | undefined, names: string[]): boolean => !!owner && kids(owner).some((c) => c.namespaceURI === W && names.includes(c.localName!));

/** The paragraphs of a main text that exist once every change is accepted, in order. */
function survivors(body: El): El[] {
  const all = body.getElementsByTagNameNS(W, 'p');
  const out: El[] = [];
  for (let i = 0; i < all.length; i++) {
    const paragraph = all.item(i) as unknown as El;
    const mark = kids(kids(paragraph, 'pPr')[0] ?? paragraph, 'rPr')[0];
    if (has(mark, ['del', 'moveFrom'])) continue; // joins the next paragraph: it is not a paragraph of the accepted text
    let gone = false;
    for (let n: Node | null = paragraph.parentNode; n && n !== body; n = n.parentNode) {
      const e = n as El;
      if (e.namespaceURI !== W) continue;
      if (e.localName === 'del' || e.localName === 'moveFrom') gone = true;
      if (e.localName === 'tr' && has(kids(e, 'trPr')[0], ['del'])) gone = true;
      if (e.localName === 'tc' && has(kids(e, 'tcPr')[0], ['cellDel'])) gone = true;
    }
    if (!gone) out.push(paragraph);
  }
  return out;
}

const serializer = new XMLSerializer();

interface LevelSig {
  start: number;
  format: string;
  text: string;
  restart?: string;
  isLgl: boolean;
}

const wVal = (owner: El, localName: string): string | undefined => {
  const child = kids(owner, localName)[0];
  return child ? (child.getAttributeNS(W, 'val') || child.getAttribute('w:val') || undefined) : undefined;
};

function parseLevelSig(lvl: El, inherit?: LevelSig): LevelSig {
  const startRaw = wVal(lvl, 'start');
  const format = wVal(lvl, 'numFmt');
  const textEl = kids(lvl, 'lvlText')[0];
  const text = textEl ? (textEl.getAttributeNS(W, 'val') || textEl.getAttribute('w:val') || '') : undefined;
  const restart = wVal(lvl, 'lvlRestart');
  const isLglEl = kids(lvl, 'isLgl')[0];
  let isLgl = inherit?.isLgl ?? false;
  if (isLglEl) {
    const val = (isLglEl.getAttributeNS(W, 'val') || isLglEl.getAttribute('w:val') || '').toLowerCase();
    isLgl = val !== '0' && val !== 'false';
  }
  return {
    start: startRaw !== undefined ? Number.parseInt(startRaw, 10) : (inherit?.start ?? 1),
    format: format ?? inherit?.format ?? 'decimal',
    text: text ?? inherit?.text ?? '',
    restart: restart ?? inherit?.restart,
    isLgl,
  };
}

/** Canonical signature per w:numId so equivalent list definitions across two numbering.xml parts match. */
export function parseNumberingSignatures(numberingXml: string): Map<string, string> {
  const doc = new DOMParser().parseFromString(numberingXml, 'application/xml');
  const root = doc.documentElement as unknown as El | null;
  const sigs = new Map<string, string>();
  if (!root) return sigs;

  const abstracts = new Map<string, { levels: Map<number, LevelSig>; numStyleLink?: string; styleLink?: string }>();
  for (const node of kids(root, 'abstractNum')) {
    const id = node.getAttributeNS(W, 'abstractNumId') || node.getAttribute('w:abstractNumId') || '';
    const levels = new Map<number, LevelSig>();
    for (const lvl of kids(node, 'lvl')) {
      const ilvlRaw = lvl.getAttributeNS(W, 'ilvl') || lvl.getAttribute('w:ilvl') || '0';
      const ilvl = Number.parseInt(ilvlRaw, 10);
      if (Number.isFinite(ilvl)) levels.set(ilvl, parseLevelSig(lvl));
    }
    abstracts.set(id, {
      levels,
      numStyleLink: wVal(node, 'numStyleLink'),
      styleLink: wVal(node, 'styleLink'),
    });
  }

  for (const node of kids(root, 'num')) {
    const numId = node.getAttributeNS(W, 'numId') || node.getAttribute('w:numId') || '';
    if (!numId) continue;
    const abstractId = wVal(node, 'abstractNumId') ?? '';
    const base = abstracts.get(abstractId);
    const levels = new Map<number, LevelSig>(base ? [...base.levels.entries()].map(([k, v]) => [k, { ...v }]) : []);
    for (const ov of kids(node, 'lvlOverride')) {
      const ilvlRaw = ov.getAttributeNS(W, 'ilvl') || ov.getAttribute('w:ilvl') || '0';
      const ilvl = Number.parseInt(ilvlRaw, 10);
      if (!Number.isFinite(ilvl)) continue;
      const lvl = kids(ov, 'lvl')[0];
      if (lvl) levels.set(ilvl, parseLevelSig(lvl, levels.get(ilvl)));
      const startOv = wVal(ov, 'startOverride');
      if (startOv !== undefined) {
        const cur = levels.get(ilvl) ?? { start: 1, format: 'decimal', text: '', isLgl: false };
        levels.set(ilvl, { ...cur, start: Number.parseInt(startOv, 10) });
      }
    }
    const sorted = [...levels.entries()].sort(([a], [b]) => a - b);
    sigs.set(
      numId,
      JSON.stringify({
        numStyleLink: base?.numStyleLink ?? null,
        styleLink: base?.styleLink ?? null,
        levels: sorted,
      }),
    );
  }
  return sigs;
}

function numIdOf(paragraph: El): string | undefined {
  const pPr = kids(paragraph, 'pPr')[0];
  if (!pPr) return undefined;
  const numPr = kids(pPr, 'numPr')[0];
  if (!numPr) return undefined;
  return wVal(numPr, 'numId');
}

function pickBestCandidate(candidates: string[], preferredId: string): string | undefined {
  if (candidates.length === 0) return undefined;
  if (candidates.includes(preferredId)) return preferredId;
  return [...candidates].sort((a, b) => Number.parseInt(b, 10) - Number.parseInt(a, 10))[0];
}

function buildNumIdMap(
  body: El,
  ours: El[],
  theirs: El[],
  trackedNumberingXml?: string,
  modifiedNumberingXml?: string,
): Map<string, string> {
  const map = new Map<string, string>();
  if (!trackedNumberingXml || !modifiedNumberingXml) return map;
  const modSigs = parseNumberingSignatures(modifiedNumberingXml);
  const trkSigs = parseNumberingSignatures(trackedNumberingXml);

  // Pass 1: observed survivor consensus (exact definition match).
  const votes = new Map<string, Map<string, number>>();
  for (let i = 0; i < ours.length; i++) {
    const m = numIdOf(theirs[i]!);
    const t = numIdOf(ours[i]!);
    if (!m || m === '0' || !t || t === '0') continue;
    const modSig = modSigs.get(m);
    if (!modSig || trkSigs.get(t) !== modSig) continue;
    let perTarget = votes.get(m);
    if (!perTarget) votes.set(m, (perTarget = new Map()));
    perTarget.set(t, (perTarget.get(t) ?? 0) + 1);
  }
  for (const [m, perTarget] of votes) {
    let bestT: string | undefined;
    let bestCount = -1;
    for (const [t, count] of perTarget) {
      if (
        count > bestCount ||
        (count === bestCount && bestT !== undefined && (t === m || (bestT !== m && Number.parseInt(t, 10) > Number.parseInt(bestT, 10))))
      ) {
        bestT = t;
        bestCount = count;
      }
    }
    if (bestT) map.set(m, bestT);
  }

  // Pass 2: structural fallback for any modified numId not mapped in Pass 1.
  const survivorSet = new Set(ours);
  const deletedTrackedIds = new Set<string>();
  const allParas = body.getElementsByTagNameNS(W, 'p');
  for (let i = 0; i < allParas.length; i++) {
    const p = allParas.item(i) as unknown as El;
    if (survivorSet.has(p)) continue;
    const t = numIdOf(p);
    if (t && t !== '0') deletedTrackedIds.add(t);
  }
  const usedTracked = new Set(map.values());
  for (const [m, modSig] of modSigs) {
    if (map.has(m)) continue;
    const matching = [...trkSigs.entries()].filter(([, sig]) => sig === modSig).map(([t]) => t);
    if (matching.length === 0) continue;
    const freeAndLive = matching.filter((t) => !usedTracked.has(t) && !deletedTrackedIds.has(t));
    const free = matching.filter((t) => !usedTracked.has(t));
    const chosen = pickBestCandidate(freeAndLive, m) ?? pickBestCandidate(free, m) ?? pickBestCandidate(matching, m);
    if (chosen) {
      map.set(m, chosen);
      usedTracked.add(chosen);
    }
  }
  return map;
}

function remapNumPrNode(numPr: El, numIdMap: Map<string, string>): void {
  const numIdEl = kids(numPr, 'numId')[0];
  if (!numIdEl) return;
  const cur = numIdEl.getAttributeNS(W, 'val') || numIdEl.getAttribute('w:val');
  if (!cur || cur === '0') return;
  const mapped = numIdMap.get(cur);
  if (!mapped || mapped === cur) return;
  const prefix = numIdEl.prefix || 'w';
  if (numIdEl.hasAttributeNS(W, 'val')) numIdEl.setAttributeNS(W, `${prefix}:val`, mapped);
  else numIdEl.setAttribute('w:val', mapped);
}

/** A paragraph's own layout properties, as text, for comparing (attribute spacing and namespace declarations aside). */
const layoutOf = (paragraph: El, numIdMap?: Map<string, string>): string =>
  kids(kids(paragraph, 'pPr')[0] ?? paragraph)
    .filter((c) => paragraph !== c.parentNode && !(c.namespaceURI === W && KEPT.has(c.localName!)))
    .map((c) => {
      let node = c;
      if (numIdMap && numIdMap.size > 0 && isW(c, 'numPr')) {
        node = c.cloneNode(true) as unknown as El;
        remapNumPrNode(node, numIdMap);
      }
      return serializer
        .serializeToString(node as unknown as Parameters<XMLSerializer['serializeToString']>[0])
        .replace(/ xmlns:\w+="[^"]*"/g, '')
        .replace(/<w:numberingChange\b[^>]*\/>/g, '')
        .replace(/\s+\/>/g, '/>')
        .replace(/ w:rsid\w*="[^"]*"/g, '');
    })
    .join('');

/** Returns the engine's main text with its surviving paragraphs' properties made the modified document's, or undefined if nothing needed changing or the two do not line up. */
export function repairParagraphProperties(
  trackedDocumentXml: string,
  modifiedDocumentXml: string,
  numbering?: { trackedNumberingXml?: string; modifiedNumberingXml?: string },
): string | undefined {
  const tracked = new DOMParser().parseFromString(trackedDocumentXml, 'application/xml');
  const modified = new DOMParser().parseFromString(modifiedDocumentXml, 'application/xml');
  const body = tracked.getElementsByTagNameNS(W, 'body').item(0) as unknown as El | null;
  const modifiedBody = modified.getElementsByTagNameNS(W, 'body').item(0) as unknown as El | null;
  if (!body || !modifiedBody) return undefined;
  const ours = survivors(body);
  const theirs = survivors(modifiedBody);
  if (ours.length !== theirs.length) return undefined;

  const numIdMap = buildNumIdMap(body, ours, theirs, numbering?.trackedNumberingXml, numbering?.modifiedNumberingXml);

  let changed = false;
  ours.forEach((paragraph, index) => {
    const wanted = theirs[index]!;
    if (layoutOf(paragraph) === layoutOf(wanted, numIdMap)) return;
    const source = kids(wanted, 'pPr')[0];
    let pPr = kids(paragraph, 'pPr')[0];
    if (!pPr) {
      if (!source) return;
      pPr = tracked.createElementNS(W, `${paragraph.prefix ?? 'w'}:pPr`) as unknown as El;
      paragraph.insertBefore(pPr, paragraph.firstChild);
    }
    for (const child of kids(pPr)) if (!(child.namespaceURI === W && KEPT.has(child.localName!))) pPr.removeChild(child);
    const before = kids(pPr)[0] ?? null; // the kept children come last in a w:pPr
    if (source) {
      for (const child of kids(source)) {
        if (isW(child, 'rPr') || isW(child, 'sectPr') || isW(child, 'pPrChange')) continue;
        const imported = tracked.importNode(
          child as unknown as Parameters<typeof tracked.importNode>[0],
          true,
        ) as unknown as El;
        if (numIdMap.size > 0 && isW(imported, 'numPr')) remapNumPrNode(imported, numIdMap);
        pPr.insertBefore(imported as unknown as Node, before as unknown as Node | null);
      }
    }
    changed = true;
  });
  return changed ? serializer.serializeToString(tracked as unknown as Parameters<XMLSerializer['serializeToString']>[0]) : undefined;
}
