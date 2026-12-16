/**
 * Independent Phase 1 Checker (`pdfjs-dist` + `saxes`) for PDF-to-PDF and Word-to-PDF comparisons.
 *
 * Trusts nothing from Producer JSON or tokens: re-reads both raw uploads, the Static Redline
 * Word export, the Flowing Redline PDF export, and the Annotated Original PDF export directly from
 * bytes, plus app-observed `ocrAudit` and `visualAudit` records. Fails closed on every error.
 */
import { leftoverTrackedChanges } from './detail-checks';
import { STANDARD_COLOURS, type StaticKind } from './formatting';
import { DocxPackage, PackageError } from './package';
import { PdfError, readPdf, type PdfChar, type PdfReading, type PdfShape } from './pdf';
import {
  CHECK_TITLES,
  PDF_COMPARE_CHECKS,
  PDF_COMPARE_TIER,
  type CheckFailure,
  type CheckId,
  type CheckReport,
  type CheckResult,
} from './report';
import { CHAR, kindOfCode, readStories, type StoryReading } from './stories';
import { structureProblems } from './structure';

export type Phase1InputKind = 'pdf' | 'docx';

export interface OcrAuditEntry {
  page: number;
  tokenCount: number;
}

export interface OcrAudit {
  original: OcrAuditEntry[];
  modified: OcrAuditEntry[];
}

export interface VisualPairAudit {
  origPage?: number;
  modPage?: number;
  kind: 'matched' | 'inserted_page' | 'deleted_page';
}

export interface PdfCompareCheckInput {
  original: Uint8Array;
  modified: Uint8Array;
  originalKind: Phase1InputKind;
  modifiedKind: Phase1InputKind;
  originalName: string;
  modifiedName: string;
  comparedAt: string;
  flowingPdf: Uint8Array;
  staticDocx: Uint8Array;
  ocrAudit: OcrAudit;
  visualAudit: VisualPairAudit[];
  /** Optional neutral page pairs emitted by diff for graphics-diff checking. */
  pagePairs?: VisualPairAudit[];
}

export interface AnnotatedPdfCheckInput {
  targetPdf: Uint8Array;
  annotatedPdf: Uint8Array;
  expectedVisualCount?: number;
}

const pass = (id: CheckId, note?: string): CheckResult => ({
  id,
  title: CHECK_TITLES[id],
  passed: true,
  note,
});

const fail = (id: CheckId, failure: CheckFailure): CheckResult => ({
  id,
  title: CHECK_TITLES[id],
  passed: false,
  failure,
});

function describeError(error: unknown): string {
  if (error instanceof PdfError || error instanceof PackageError) return error.message;
  return `The check could not be completed (${error instanceof Error ? error.message : String(error)}).`;
}

function isNearColour(colour: string, target: string, tol = 2): boolean {
  if (colour.length !== 6) return false;
  for (let i = 0; i < 6; i += 2) {
    const a = parseInt(colour.slice(i, i + 2), 16);
    const b = parseInt(target.slice(i, i + 2), 16);
    if (!Number.isFinite(a) || !Number.isFinite(b) || Math.abs(a - b) > tol) return false;
  }
  return true;
}

function countAlnumChars(text: string): { counts: Map<string, number>; total: number } {
  const counts = new Map<string, number>();
  let total = 0;
  for (const rawCh of text.normalize('NFKC')) {
    const lower = rawCh.toLowerCase();
    if (/[\p{L}\p{N}]/u.test(lower)) {
      counts.set(lower, (counts.get(lower) ?? 0) + 1);
      total += 1;
    }
  }
  return { counts, total };
}

function multisetRecall(source: Map<string, number>, totalSource: number, target: Map<string, number>): number {
  if (totalSource === 0) return 1;
  let matched = 0;
  for (const [ch, need] of source) {
    const have = target.get(ch) ?? 0;
    matched += Math.min(need, have);
  }
  return matched / totalSource;
}

/**
 * Normalizes typography artifacts identically to `crates/redline-pdf-core/src/ir.rs`
 * without NFKC-expanding vulgar fractions (`½`, `¼`, `¾`).
 */
function normalizeTypography(raw: string): string {
  let out = '';
  for (const ch of raw) {
    switch (ch) {
      case '\u00AD':
      case '\u200B':
      case '\u200C':
      case '\u200D':
      case '\uFEFF':
        break;
      case '\u00A0':
      case '\u2007':
      case '\u202F':
      case '\u2009':
        out += ' ';
        break;
      case '\u2018':
      case '\u2019':
      case '\u201B':
      case '\u2032':
        out += "'";
        break;
      case '\u201C':
      case '\u201D':
      case '\u201F':
      case '\u2033':
        out += '"';
        break;
      case '\u2013':
      case '\u2014':
      case '\u2212':
        out += '-';
        break;
      case '\uFB00':
        out += 'ff';
        break;
      case '\uFB01':
        out += 'fi';
        break;
      case '\uFB02':
        out += 'fl';
        break;
      case '\uFB03':
        out += 'ffi';
        break;
      case '\uFB04':
        out += 'ffl';
        break;
      default:
        out += ch;
        break;
    }
  }
  return out.trim();
}

const SHORT_ROMAN = new Set([
  'i',
  'ii',
  'iii',
  'iv',
  'vi',
  'vii',
  'viii',
  'ix',
  'xi',
  'xii',
  'xiii',
  'xiv',
  'xv',
  'xvi',
  'xvii',
  'xviii',
  'xix',
  'xx',
]);

/**
 * Mirrors normalized margin-line repetition stripping independently so repeating
 * headers/footers and standalone page numbers on >= 2-page PDFs do not trigger false
 * missing-text errors.
 */
function normalizeMarginSig(line: string): string {
  const norm = normalizeTypography(line).toLowerCase();
  let result = '';
  let inSpace = false;
  let tokenBuf = '';

  const flushWord = (): void => {
    if (!tokenBuf) return;
    if (SHORT_ROMAN.has(tokenBuf)) {
      result += '#';
    } else {
      let prevDigit = false;
      for (const ch of tokenBuf) {
        if (ch >= '0' && ch <= '9') {
          if (!prevDigit) {
            result += '#';
            prevDigit = true;
          }
        } else {
          prevDigit = false;
          result += ch;
        }
      }
    }
    tokenBuf = '';
  };

  for (const ch of norm) {
    if (/[\p{L}\p{N}]/u.test(ch)) {
      tokenBuf += ch;
      inSpace = false;
    } else {
      flushWord();
      if (/\s/.test(ch)) {
        if (!inSpace && result.length > 0) {
          result += ' ';
          inSpace = true;
        }
      } else {
        result += ch;
        inSpace = false;
      }
    }
  }
  flushWord();
  return result.trim();
}

function isStandalonePageNumber(normSig: string): boolean {
  const trimmed = normSig.replace(/^[\s\-|[\]()]+|[\s\-|[\]()]+$/g, '');
  return (
    trimmed === '#' ||
    trimmed === 'page #' ||
    trimmed === 'page # of #' ||
    trimmed === 'p. #' ||
    trimmed === 'p #' ||
    trimmed === '# / #' ||
    trimmed === '#/ #' ||
    trimmed === '# /#' ||
    trimmed === '#/#'.trim()
  );
}

function joinPdfLineChars(sorted: PdfChar[]): string {
  let out = '';
  let prev: PdfChar | undefined;
  for (const ch of sorted) {
    if (prev) {
      const gap = ch.x - (prev.x + prev.width);
      const refSize = Math.max(4, Math.min(prev.size, ch.size));
      if (gap > Math.max(0.8, refSize * 0.2)) {
        out += ' ';
      }
    }
    out += ch.c;
    prev = ch;
  }
  return out;
}

function extractPdfSideReadableText(reading: PdfReading, ocrPages: Set<number>): string {
  const perPageChars = new Map<number, PdfChar[]>();
  for (const ch of reading.chars) {
    if (ch.artifact || ocrPages.has(ch.page)) continue;
    let arr = perPageChars.get(ch.page);
    if (!arr) {
      arr = [];
      perPageChars.set(ch.page, arr);
    }
    arr.push(ch);
  }

  const strippedChars = new Set<PdfChar>();
  const activePagesCount = perPageChars.size;
  if (reading.pages >= 2 && activePagesCount >= 2) {
    interface MarginCandidate {
      key: string;
      norm: string;
      chars: PdfChar[];
    }
    const candidates: MarginCandidate[] = [];
    const sigPageSets = new Map<string, Set<number>>();

    for (const [pageNum, pChars] of perPageChars) {
      const [, h] = reading.sizes[pageNum - 1] ?? [612, 792];
      const [, originY] = reading.origins[pageNum - 1] ?? [0, 0];

      // Pre-select characters near top/bottom margin regions, then group into visual lines
      // matching pdf_extract.rs top/bottom 12% line-box rules.
      const nearMargin = pChars.filter((ch) => {
        const estSize = Math.max(4, ch.size);
        const yBaseTop = h - (ch.y - originY);
        const glyphTop = yBaseTop - estSize * 0.8;
        const glyphBottom = yBaseTop + estSize * 0.2;
        return glyphTop <= h * 0.14 || glyphBottom >= h * 0.86;
      });
      nearMargin.sort((a, b) => b.y - a.y || a.x - b.x);

      const lineBuckets: { meanY: number; chars: PdfChar[] }[] = [];
      for (const ch of nearMargin) {
        const tol = Math.max(2.5, Math.min(6.0, Math.max(4, ch.size) * 0.4));
        let target: { meanY: number; chars: PdfChar[] } | undefined;
        for (let idx = lineBuckets.length - 1; idx >= 0; idx--) {
          const b = lineBuckets[idx]!;
          if (Math.abs(b.meanY - ch.y) <= tol) {
            target = b;
            break;
          }
        }
        if (target) {
          const n = target.chars.length;
          target.meanY = (target.meanY * n + ch.y) / (n + 1);
          target.chars.push(ch);
        } else {
          lineBuckets.push({ meanY: ch.y, chars: [ch] });
        }
      }

      for (const bucket of lineBuckets) {
        bucket.chars.sort((a, b) => a.x - b.x);
        let lineYTop = Infinity;
        let lineYBottom = -Infinity;
        for (const ch of bucket.chars) {
          const estSize = Math.max(4, ch.size);
          const yBaseTop = h - (ch.y - originY);
          lineYTop = Math.min(lineYTop, yBaseTop - estSize * 0.8);
          lineYBottom = Math.max(lineYBottom, yBaseTop + estSize * 0.2);
        }
        const edge: 'top' | 'bottom' | null =
          lineYTop <= h * 0.12 ? 'top' : lineYBottom >= h * 0.88 ? 'bottom' : null;
        if (!edge) continue;

        const norm = normalizeMarginSig(joinPdfLineChars(bucket.chars));
        if (!norm) continue;
        const key = `${edge}\0${norm}`;
        let pagesSet = sigPageSets.get(key);
        if (!pagesSet) {
          pagesSet = new Set<number>();
          sigPageSets.set(key, pagesSet);
        }
        pagesSet.add(pageNum);
        candidates.push({ key, norm, chars: bucket.chars });
      }
    }

    for (const cand of candidates) {
      const count = sigPageSets.get(cand.key)?.size ?? 0;
      const repeats = count >= 2 && count * 10 >= activePagesCount * 4;
      if (repeats || isStandalonePageNumber(cand.norm)) {
        for (const ch of cand.chars) {
          strippedChars.add(ch);
        }
      }
    }
  }

  const out: string[] = [];
  for (let p = 1; p <= reading.pages; p++) {
    if (ocrPages.has(p)) continue;
    const pChars = perPageChars.get(p);
    if (!pChars || pChars.length === 0) continue;
    const kept = strippedChars.size === 0 ? pChars : pChars.filter((ch) => !strippedChars.has(ch));
    out.push(joinPdfLineChars(kept));
  }
  return out.join('\n');
}

function realTextOnly(text: string, meta: string): string {
  let out = '';
  for (let i = 0; i < text.length; i++) {
    if ((meta.charCodeAt(i) & CHAR.isText) !== 0) {
      out += text[i]!;
    }
  }
  return out;
}

function extractDocxUploadReadableText(pkg: DocxPackage): string {
  const reading = readStories(pkg, 'accepted', 'tracked');
  const out: string[] = [];
  for (const story of reading.stories) {
    if (story.kind === 'header' || story.kind === 'footer') continue;
    for (const para of story.details) {
      if (para.cover) continue;
      if (para.number) out.push(para.number);
      const text = realTextOnly(para.text, para.meta);
      if (text) out.push(text);
    }
  }
  return out.join(' ');
}

function extractStaticDocxSideText(reading: StoryReading): string {
  const out: string[] = [];
  for (const story of reading.stories) {
    if (story.kind === 'header' || story.kind === 'footer') continue;
    for (const para of story.details) {
      if (para.cover) continue;
      const text = realTextOnly(para.text, para.meta);
      if (text) out.push(text);
    }
  }
  return out.join(' ');
}

function extractFlowingPdfBodySide(flowing: PdfReading, side: 'original' | 'modified'): {
  text: string;
  hasBlue: boolean;
  hasRed: boolean;
  hasGreen: boolean;
} {
  let hasBlue = false;
  let hasRed = false;
  let hasGreen = false;
  const out: string[] = [];

  // Pre-filter bottom-margin running page number footer lines (`Page N of M` in muted gray).
  const footerIndicesToSkip = new Set<number>();
  const pageFooterBuckets = new Map<string, { idx: number; char: PdfChar }[]>();
  flowing.chars.forEach((ch, idx) => {
    if (ch.page <= 1) return;
    if (ch.y < 52 && isNearColour(ch.color, '595959', 8)) {
      const key = `${ch.page}:${Math.round(ch.y / 4)}`;
      let arr = pageFooterBuckets.get(key);
      if (!arr) {
        arr = [];
        pageFooterBuckets.set(key, arr);
      }
      arr.push({ idx, char: ch });
    }
  });
  for (const arr of pageFooterBuckets.values()) {
    arr.sort((a, b) => a.char.x - b.char.x);
    const joined = arr.map((item) => item.char.c).join('');
    if (/^Page\d+of\d+$/i.test(joined)) {
      for (const item of arr) footerIndicesToSkip.add(item.idx);
    }
  }

  flowing.chars.forEach((ch, idx) => {
    if (ch.page <= 1 || footerIndicesToSkip.has(idx)) return;
    const isBlue = isNearColour(ch.color, '0000FF', 3);
    const isRed = isNearColour(ch.color, 'FF0000', 3);
    const isGreen = isNearColour(ch.color, '008000', 3);
    if (isBlue) hasBlue = true;
    if (isRed) hasRed = true;
    if (isGreen) hasGreen = true;

    if (side === 'original') {
      if (!isBlue) out.push(ch.c);
    } else {
      if (!isRed) out.push(ch.c);
    }
  });

  return { text: out.join(''), hasBlue, hasRed, hasGreen };
}

/** Counts tokens independently matching the legal-token boundaries in `ir.rs`. */
function countLegalTokens(text: string): number {
  const cleaned = normalizeTypography(text);
  const chars = [...cleaned];
  const isWord = (c: string): boolean => /[\p{L}\p{N}_]/u.test(c);
  const isDigit = (c: string): boolean => /^[0-9]$/.test(c);

  let count = 0;
  let i = 0;
  while (i < chars.length) {
    const ch = chars[i]!;
    if (/\s/.test(ch)) {
      i += 1;
      continue;
    }
    if (isDigit(ch)) {
      let j = i + 1;
      while (j < chars.length) {
        const c = chars[j]!;
        if (isDigit(c)) j += 1;
        else if ((c === ',' || c === '.') && j + 1 < chars.length && isDigit(chars[j + 1]!)) j += 1;
        else break;
      }
      while (j < chars.length && /[\p{L}\p{N}]/u.test(chars[j]!)) j += 1;
      count += 1;
      i = j;
      continue;
    }
    if (isWord(ch)) {
      let j = i + 1;
      while (j < chars.length) {
        const c = chars[j]!;
        if (isWord(c)) j += 1;
        else if ((c === "'" || c === '-' || c === '\u2019') && j + 1 < chars.length && isWord(chars[j + 1]!)) j += 1;
        else break;
      }
      count += 1;
      i = j;
      continue;
    }
    count += 1;
    i += 1;
  }
  return count;
}

function countStyledDocxTokens(reading: StoryReading): Record<StaticKind, number> {
  const totals: Record<StaticKind, number> = {
    inserted: 0,
    deleted: 0,
    movedFrom: 0,
    movedTo: 0,
  };

  for (const story of reading.stories) {
    if (story.kind === 'header' || story.kind === 'footer') continue;
    for (const para of story.details) {
      if (para.cover) continue;
      let runKind: StaticKind | undefined;
      let runText = '';
      const flush = (): void => {
        if (runKind && runText.trim().length > 0) {
          totals[runKind] += countLegalTokens(runText);
        }
        runText = '';
      };

      for (let i = 0; i < para.text.length; i++) {
        const code = para.meta.charCodeAt(i);
        const k = (code & CHAR.isText) !== 0 ? kindOfCode(code) : undefined;
        if (k !== runKind) {
          flush();
          runKind = k;
        }
        if (runKind) runText += para.text[i]!;
      }
      flush();
    }
  }
  return totals;
}

function findRequiredOcrPages(reading: PdfReading): number[] {
  const visibleCount = new Array<number>(reading.pages).fill(0);
  for (const ch of reading.chars) {
    if (ch.page >= 1 && ch.page <= reading.pages) {
      visibleCount[ch.page - 1]! += 1;
    }
  }

  const hasPicture = new Array<boolean>(reading.pages).fill(false);
  const graphicCoverage = new Array<number>(reading.pages).fill(0);
  for (const shape of reading.shapes) {
    const p = shape.page;
    if (p < 1 || p > reading.pages) continue;
    const [w, h] = reading.sizes[p - 1] ?? [612, 792];
    const pageArea = Math.max(1, w * h);
    if (shape.kind === 'picture') {
      hasPicture[p - 1] = true;
    }
    if ([shape.x1, shape.y1, shape.x2, shape.y2].every(Number.isFinite)) {
      const sw = Math.max(0, shape.x2 - shape.x1);
      const sh = Math.max(0, shape.y2 - shape.y1);
      graphicCoverage[p - 1]! += (sw * sh) / pageArea;
    }
  }

  const required: number[] = [];
  for (let p = 1; p <= reading.pages; p++) {
    const vis = visibleCount[p - 1] ?? 0;
    const invis = reading.invisibleCharCounts?.[p - 1] ?? 0;
    const pic = hasPicture[p - 1] ?? false;
    const cov = graphicCoverage[p - 1] ?? 0;
    const needsOcr =
      invis >= 15 ||
      (vis < 20 && pic) ||
      (vis === 0 && (pic || cov >= 0.05));
    if (needsOcr) required.push(p);
  }
  return required;
}

function pageNonTextGraphicSignature(shapes: PdfShape[], page: number): string {
  const relevant = shapes
    .filter((s) => {
      if (s.page !== page) return false;
      if (s.kind === 'picture' || s.kind === 'shading') return true;
      if (![s.x1, s.y1, s.x2, s.y2].every(Number.isFinite)) return true;
      // Ignore thin horizontal typography underlines/table rules (`<= 3 pt` tall)
      return !(s.x2 - s.x1 > 3 && s.y2 - s.y1 <= 3);
    })
    .map(
      (s) =>
        `${s.kind}:${s.color}:${Math.round(s.x1)}:${Math.round(s.y1)}:${Math.round(s.x2)}:${Math.round(s.y2)}`,
    )
    .sort();
  return relevant.join('|');
}

function parseCoverCountsFromLines(lines: string[]): { insertions?: number; deletions?: number; moves?: number } {
  const joined = lines.join('\n');
  const insMatch = /Insertions:\s*(\d+)/.exec(joined);
  const delMatch = /Deletions:\s*(\d+)/.exec(joined);
  const moveMatch = /Moves:\s*(\d+)/.exec(joined);
  return {
    insertions: insMatch ? Number(insMatch[1]) : undefined,
    deletions: delMatch ? Number(delMatch[1]) : undefined,
    moves: moveMatch ? Number(moveMatch[1]) : undefined,
  };
}

function parseCoverCountsCompact(compactText: string): { insertions?: number; deletions?: number; moves?: number } {
  const insMatch = /Insertions:(\d+)/.exec(compactText);
  const delMatch = /Deletions:(\d+)/.exec(compactText);
  const moveMatch = /Moves:(\d+)/.exec(compactText);
  return {
    insertions: insMatch ? Number(insMatch[1]) : undefined,
    deletions: delMatch ? Number(delMatch[1]) : undefined,
    moves: moveMatch ? Number(moveMatch[1]) : undefined,
  };
}

export async function checkPdfCompare(input: PdfCompareCheckInput): Promise<CheckReport> {
  const failAll = (message: string): CheckReport => ({
    output: 'pdf-compare',
    passed: false,
    checks: PDF_COMPARE_CHECKS.map((id) => fail(id, { message })),
  });

  let origPdfReading: PdfReading | undefined;
  let modPdfReading: PdfReading | undefined;
  let origDocxPkg: DocxPackage | undefined;
  let modDocxPkg: DocxPackage | undefined;
  let flowingReading: PdfReading;
  let staticPkg: DocxPackage;

  try {
    if (input.originalKind === 'pdf') origPdfReading = await readPdf(input.original);
    else origDocxPkg = await DocxPackage.open(input.original);

    if (input.modifiedKind === 'pdf') modPdfReading = await readPdf(input.modified);
    else modDocxPkg = await DocxPackage.open(input.modified);

    flowingReading = await readPdf(input.flowingPdf);
    staticPkg = await DocxPackage.open(input.staticDocx);
  } catch (error) {
    return failAll(describeError(error));
  }

  let staticOrigView: StoryReading;
  let staticModView: StoryReading;
  try {
    staticOrigView = readStories(staticPkg, 'rejected', 'static', STANDARD_COLOURS);
    staticModView = readStories(staticPkg, 'accepted', 'static', STANDARD_COLOURS);
  } catch (error) {
    return failAll(describeError(error));
  }

  const origOcrSet = new Set(input.ocrAudit.original.map((e) => e.page));
  const modOcrSet = new Set(input.ocrAudit.modified.map((e) => e.page));

  const checkCoverage = (
    id: 'pdf-cmp-orig-coverage' | 'pdf-cmp-mod-coverage',
    side: 'original' | 'modified',
    pdfReading: PdfReading | undefined,
    docxPkg: DocxPackage | undefined,
    ocrSet: Set<number>,
    staticSideView: StoryReading,
  ): CheckResult => {
    try {
      const uploadText = pdfReading
        ? extractPdfSideReadableText(pdfReading, ocrSet)
        : extractDocxUploadReadableText(docxPkg!);
      const { counts: srcCounts, total: srcTotal } = countAlnumChars(uploadText);
      const staticCounts = countAlnumChars(extractStaticDocxSideText(staticSideView)).counts;
      const flowingSide = extractFlowingPdfBodySide(flowingReading, side);
      const flowingCounts = countAlnumChars(flowingSide.text).counts;

      const staticRecall = multisetRecall(srcCounts, srcTotal, staticCounts);
      const flowingRecall = multisetRecall(srcCounts, srcTotal, flowingCounts);

      if (staticRecall < 0.99) {
        return fail(id, {
          message: `Word Static Redline is missing readable text from the ${side} document.`,
          expected: `>= 99.0% coverage of ${srcTotal} readable characters`,
          found: `${(staticRecall * 100).toFixed(2)}% in Word Static Redline`,
        });
      }
      if (flowingRecall < 0.99) {
        return fail(id, {
          message: `Flowing Redline PDF is missing readable text from the ${side} document.`,
          expected: `>= 99.0% coverage of ${srcTotal} readable characters`,
          found: `${(flowingRecall * 100).toFixed(2)}% in Flowing Redline PDF`,
        });
      }
      return pass(id, `${srcTotal} readable ${side} characters covered (>= 99%) in Word and PDF exports.`);
    } catch (error) {
      return fail(id, { message: describeError(error) });
    }
  };

  const origCoverage = checkCoverage(
    'pdf-cmp-orig-coverage',
    'original',
    origPdfReading,
    origDocxPkg,
    origOcrSet,
    staticOrigView,
  );
  const modCoverage = checkCoverage(
    'pdf-cmp-mod-coverage',
    'modified',
    modPdfReading,
    modDocxPkg,
    modOcrSet,
    staticModView,
  );

  // 3. OCR coverage check (accepts tokenCount: 0 on blank/cursive signature scans when recorded in ocrAudit)
  const checkOcrCoverage = (): CheckResult => {
    try {
      const missingParts: string[] = [];
      if (origPdfReading) {
        const req = findRequiredOcrPages(origPdfReading);
        const missing = req.filter((p) => !origOcrSet.has(p));
        if (missing.length > 0) missingParts.push(`original page(s) ${missing.join(', ')}`);
      }
      if (modPdfReading) {
        const req = findRequiredOcrPages(modPdfReading);
        const missing = req.filter((p) => !modOcrSet.has(p));
        if (missing.length > 0) missingParts.push(`modified page(s) ${missing.join(', ')}`);
      }
      if (missingParts.length > 0) {
        return fail('pdf-cmp-ocr-coverage', {
          message: `One or more scanned or hidden-text pages were not scanned by offline OCR (${missingParts.join('; ')}).`,
          expected: 'Every scanned or hidden 3-Tr page recorded in OCR coverage audit',
          found: `Skipped: ${missingParts.join('; ')}`,
        });
      }

      const ocrTokensRecognized =
        input.ocrAudit.original.reduce((sum, e) => sum + e.tokenCount, 0) +
        input.ocrAudit.modified.reduce((sum, e) => sum + e.tokenCount, 0);
      if (ocrTokensRecognized > 0) {
        const staticNonCoverChars =
          countAlnumChars(extractStaticDocxSideText(staticModView)).total +
          countAlnumChars(extractStaticDocxSideText(staticOrigView)).total;
        const flowingBodyChars = countAlnumChars(
          flowingReading.chars
            .filter((c) => c.page > 1)
            .map((c) => c.c)
            .join(''),
        ).total;
        if (staticNonCoverChars === 0 || flowingBodyChars === 0) {
          return fail('pdf-cmp-ocr-coverage', {
            message: 'Offline OCR recognized text, but the generated outputs hold no recognized body text.',
            expected: `non-empty outputs reflecting ${ocrTokensRecognized} recognized OCR token(s)`,
            found: `static chars=${staticNonCoverChars}, flowing chars=${flowingBodyChars}`,
          });
        }
      }
      const auditedTotal = input.ocrAudit.original.length + input.ocrAudit.modified.length;
      return pass(
        'pdf-cmp-ocr-coverage',
        auditedTotal === 0
          ? 'No scanned or hidden-layer pages needed OCR.'
          : `${auditedTotal} scanned/hidden-layer page(s) verified in offline OCR audit.`,
      );
    } catch (error) {
      return fail('pdf-cmp-ocr-coverage', { message: describeError(error) });
    }
  };

  // 4. Consistency check across Static DOCX & Flowing Redline PDF cover, styles, and leftover markup
  const checkConsistency = (): CheckResult => {
    try {
      const structErrs = structureProblems(staticPkg);
      if (structErrs.length > 0) {
        return fail('pdf-cmp-consistency', { message: structErrs[0]! });
      }
      const leftover = leftoverTrackedChanges(staticPkg);
      if (leftover.length > 0) {
        return fail('pdf-cmp-consistency', { message: leftover[0]! });
      }

      const PHASE1_COVER_PHRASE = 'Character & Visual Coverage Verified (Layout Reconstructed)';
      const coverLines = staticModView.cover;
      const coverJoined = coverLines.join('\n');
      if (coverLines.length === 0) {
        return fail('pdf-cmp-consistency', { message: 'Word Static Redline is missing its cover page.' });
      }
      if (/Mathematically Verified/i.test(coverJoined)) {
        return fail('pdf-cmp-consistency', {
          message: 'Phase 1 output falsely claims "Mathematically Verified".',
          expected: PDF_COMPARE_TIER,
          found: 'Mathematically Verified',
        });
      }
      if (!coverJoined.includes(PDF_COMPARE_TIER) && !coverJoined.includes(PHASE1_COVER_PHRASE)) {
        return fail('pdf-cmp-consistency', {
          message: 'Word Static Redline cover page is missing the Phase 1 verification tier notice.',
          expected: PDF_COMPARE_TIER,
        });
      }
      if (
        !coverJoined.includes(`Original: ${input.originalName}`) ||
        !coverJoined.includes(`Modified: ${input.modifiedName}`) ||
        !coverJoined.includes(`Compared: ${input.comparedAt}`)
      ) {
        return fail('pdf-cmp-consistency', {
          message: 'Word Static Redline cover page file names or timestamp do not match this comparison.',
        });
      }

      const docxCounts = parseCoverCountsFromLines(coverLines);
      if (
        docxCounts.insertions === undefined ||
        docxCounts.deletions === undefined ||
        docxCounts.moves === undefined
      ) {
        return fail('pdf-cmp-consistency', { message: 'Word Static Redline cover page is missing change counts.' });
      }

      const flowingCoverCompact = flowingReading.chars
        .filter((c) => c.page === 1)
        .map((c) => c.c)
        .join('');
      if (/MathematicallyVerified/i.test(flowingCoverCompact)) {
        return fail('pdf-cmp-consistency', {
          message: 'Flowing Redline PDF cover page falsely claims "Mathematically Verified".',
        });
      }
      if (
        !flowingCoverCompact.includes(PDF_COMPARE_TIER.replace(/\s+/g, '')) &&
        !flowingCoverCompact.includes(PHASE1_COVER_PHRASE.replace(/\s+/g, ''))
      ) {
        return fail('pdf-cmp-consistency', {
          message: 'Flowing Redline PDF cover page is missing the Phase 1 verification tier notice.',
        });
      }
      const pdfCounts = parseCoverCountsCompact(flowingCoverCompact);
      if (
        pdfCounts.insertions !== docxCounts.insertions ||
        pdfCounts.deletions !== docxCounts.deletions ||
        pdfCounts.moves !== docxCounts.moves
      ) {
        return fail('pdf-cmp-consistency', {
          message: 'Cover page counts differ between Word Static Redline and Flowing Redline PDF.',
          expected: `ins=${docxCounts.insertions}, del=${docxCounts.deletions}, moves=${docxCounts.moves}`,
          found: `ins=${pdfCounts.insertions}, del=${pdfCounts.deletions}, moves=${pdfCounts.moves}`,
        });
      }

      const styledNew = countStyledDocxTokens(staticModView);
      const styledOld = countStyledDocxTokens(staticOrigView);
      if (
        styledNew.inserted !== docxCounts.insertions ||
        styledOld.deleted !== docxCounts.deletions
      ) {
        return fail('pdf-cmp-consistency', {
          message: 'Word Static Redline cover counts or change colours (blue/red) do not match its marked text.',
          expected: `inserted=${docxCounts.insertions}, deleted=${docxCounts.deletions}`,
          found: `inserted=${styledNew.inserted}, deleted=${styledOld.deleted}`,
        });
      }
      if (docxCounts.moves > 0 && (styledOld.movedFrom === 0 || styledNew.movedTo === 0)) {
        return fail('pdf-cmp-consistency', {
          message: 'Cover page reports moves, but Word Static Redline is missing green moved styling.',
        });
      }
      if (docxCounts.moves === 0 && (styledOld.movedFrom > 0 || styledNew.movedTo > 0)) {
        return fail('pdf-cmp-consistency', {
          message: 'Word Static Redline marks moves that are not reflected on the cover page.',
        });
      }

      const flowingSideMarks = extractFlowingPdfBodySide(flowingReading, 'modified');
      if (docxCounts.insertions > 0 && !flowingSideMarks.hasBlue) {
        return fail('pdf-cmp-consistency', {
          message: 'Flowing Redline PDF is missing blue markings for inserted text.',
        });
      }
      if (docxCounts.deletions > 0) {
        const origSideMarks = extractFlowingPdfBodySide(flowingReading, 'original');
        if (!origSideMarks.hasRed) {
          return fail('pdf-cmp-consistency', {
            message: 'Flowing Redline PDF is missing red markings for deleted text.',
          });
        }
      }
      if (docxCounts.moves > 0 && !flowingSideMarks.hasGreen) {
        return fail('pdf-cmp-consistency', {
          message: 'Flowing Redline PDF is missing green markings for moved text.',
        });
      }

      return pass(
        'pdf-cmp-consistency',
        `Cover counts verified (${docxCounts.insertions} insertions, ${docxCounts.deletions} deletions, ${docxCounts.moves} moves) with consistent styling and zero tracked markup.`,
      );
    } catch (error) {
      return fail('pdf-cmp-consistency', { message: describeError(error) });
    }
  };

  // 5. Visual pixel diff coverage check (PDF↔PDF only)
  const checkVisualCoverage = (): CheckResult => {
    if (input.originalKind !== 'pdf' || input.modifiedKind !== 'pdf' || !origPdfReading || !modPdfReading) {
      return pass('pdf-cmp-visual', 'Not applicable for Word-vs-PDF comparison.');
    }
    try {
      const pairsToCheck: { origPage: number; modPage: number }[] = input.pagePairs
        ? input.pagePairs
            .filter((p) => p.kind === 'matched' && p.origPage && p.modPage)
            .map((p) => ({ origPage: p.origPage!, modPage: p.modPage! }))
        : Array.from(
            { length: Math.min(origPdfReading.pages, modPdfReading.pages) },
            (_, idx) => ({ origPage: idx + 1, modPage: idx + 1 }),
          );

      const auditedKeys = new Set(
        input.visualAudit
          .filter((a) => a.origPage && a.modPage)
          .map((a) => `${a.origPage}:${a.modPage}`),
      );

      const missed: string[] = [];
      for (const pair of pairsToCheck) {
        const sigA = pageNonTextGraphicSignature(origPdfReading.shapes, pair.origPage);
        const sigB = pageNonTextGraphicSignature(modPdfReading.shapes, pair.modPage);
        if (sigA !== sigB && !auditedKeys.has(`${pair.origPage}:${pair.modPage}`)) {
          missed.push(`(${pair.origPage} vs ${pair.modPage})`);
        }
      }
      if (missed.length > 0) {
        return fail('pdf-cmp-visual', {
          message: `Page pair(s) with differing non-text graphics were not inspected visually: ${missed.join(', ')}.`,
          expected: 'All graphics-differing page pairs covered by visual pixel diff',
          found: `Missing: ${missed.join(', ')}`,
        });
      }
      return pass(
        'pdf-cmp-visual',
        `All matched page pairs with differing non-text graphics (${pairsToCheck.length} checked) were covered.`,
      );
    } catch (error) {
      return fail('pdf-cmp-visual', { message: describeError(error) });
    }
  };

  const results: CheckResult[] = [
    origCoverage,
    modCoverage,
    checkOcrCoverage(),
    checkConsistency(),
    checkVisualCoverage(),
  ];

  return {
    output: 'pdf-compare',
    passed: results.length === PDF_COMPARE_CHECKS.length && results.every((r) => r.passed),
    checks: results,
  };
}

export async function checkAnnotatedOriginalPdf(input: AnnotatedPdfCheckInput): Promise<CheckReport> {
  const id: CheckId = 'pdf-cmp-boxes';
  try {
    const target = await readPdf(input.targetPdf);
    const annotated = await readPdf(input.annotatedPdf);

    if (annotated.pages !== target.pages + 1) {
      return {
        output: 'annotated-original-pdf',
        passed: false,
        checks: [
          fail(id, {
            message: 'Annotated Original PDF does not hold the cover page plus every page of the target PDF.',
            expected: `${target.pages + 1} pages`,
            found: `${annotated.pages} pages`,
          }),
        ],
      };
    }

    const PHASE1_COVER_PHRASE = 'Character & Visual Coverage Verified (Layout Reconstructed)';
    const coverCompact = annotated.chars
      .filter((c) => c.page === 1)
      .map((c) => c.c)
      .join('');
    if (
      /MathematicallyVerified/i.test(coverCompact) ||
      (!coverCompact.includes(PDF_COMPARE_TIER.replace(/\s+/g, '')) &&
        !coverCompact.includes(PHASE1_COVER_PHRASE.replace(/\s+/g, '')))
    ) {
      return {
        output: 'annotated-original-pdf',
        passed: false,
        checks: [
          fail(id, {
            message: 'Annotated Original PDF cover page is missing the required Phase 1 verification notice.',
          }),
        ],
      };
    }

    // Check page bounds and highlight boxes on annotated pages 2..N against target pages 1..N
    let stampedBoxes = 0;
    let amberBoxes = 0;
    for (let p = 1; p <= target.pages; p++) {
      const [tw, th] = target.sizes[p - 1] ?? [0, 0];
      const [aw, ah] = annotated.sizes[p] ?? [0, 0]; // annotated page p+1 is index p
      if (Math.abs(tw - aw) > 1.5 || Math.abs(th - ah) > 1.5) {
        return {
          output: 'annotated-original-pdf',
          passed: false,
          checks: [
            fail(id, {
              message: `Annotated page ${p + 1} dimensions do not match target page ${p}.`,
              expected: `${tw.toFixed(1)} x ${th.toFixed(1)}`,
              found: `${aw.toFixed(1)} x ${ah.toFixed(1)}`,
            }),
          ],
        };
      }

      const [ox, oy] = annotated.origins[p] ?? [0, 0];
      const pageShapes = annotated.shapes.filter((s) => s.page === p + 1);
      for (const s of pageShapes) {
        if (![s.x1, s.y1, s.x2, s.y2].every(Number.isFinite)) continue;
        if (s.x1 < ox - 1 || s.y1 < oy - 1 || s.x2 > ox + aw + 1 || s.y2 > oy + ah + 1) {
          return {
            output: 'annotated-original-pdf',
            passed: false,
            checks: [
              fail(id, {
                message: `An annotation highlight on page ${p + 1} extends outside the page boundaries.`,
                where: `page ${p + 1}`,
                expected: `within [${ox}..${(ox + aw).toFixed(1)}] x [${oy}..${(oy + ah).toFixed(1)}]`,
                found: `[${s.x1.toFixed(1)}..${s.x2.toFixed(1)}] x [${s.y1.toFixed(1)}..${s.y2.toFixed(1)}]`,
              }),
            ],
          };
        }
        const isHighlightColor =
          isNearColour(s.color, '5585FF', 4) ||
          isNearColour(s.color, 'FF5A5C', 4) ||
          isNearColour(s.color, 'D97706', 4) ||
          isNearColour(s.color, '0000FF', 4) ||
          isNearColour(s.color, 'FF0000', 4) ||
          isNearColour(s.color, '008000', 4);
        if (isHighlightColor) stampedBoxes += 1;
        if (isNearColour(s.color, 'D97706', 4)) amberBoxes += 1;
      }
    }

    if ((input.expectedVisualCount ?? 0) > 0 && amberBoxes === 0) {
      return {
        output: 'annotated-original-pdf',
        passed: false,
        checks: [
          fail(id, {
            message: 'Visual differences were detected, but Annotated Original PDF holds no amber visual markers.',
          }),
        ],
      };
    }

    return {
      output: 'annotated-original-pdf',
      passed: true,
      checks: [
        pass(
          id,
          `${target.pages} target page(s) preserved after cover page with ${stampedBoxes} bounded highlight box(es).`,
        ),
      ],
    };
  } catch (error) {
    return {
      output: 'annotated-original-pdf',
      passed: false,
      checks: [fail(id, { message: describeError(error) })],
    };
  }
}
