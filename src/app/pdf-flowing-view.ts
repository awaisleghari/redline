/**
 * Renders Phase 1 Flowing Legal Redline in a sealed shadow root using the exact
 * page-box DOM structure and Litera styling used by `src/app/redline-view.ts`
 * (`.rl-docroot > .page-container > .page-box` + `.rl-pagelabel`), so `[All pages |
 * Changed pages]`, `[Dark | Light page]`, zoom-to-fit, and `[N / Total ↑ ↓]`
 * work identically.
 */
import { standInFor } from '../common/font-stand-ins';
import type { PdfExportMeta } from '../producer/local-exporters';
import type {
  DiffHunk,
  DocTypography,
  PdfCompareOutput,
  RenderedRedlineBlock,
  StyledRun,
} from '../producer/pdf-protocol';
import { fontsSettled, provideFonts } from './fonts';
import type { PagesView } from './redline-view';

export interface StopPageHint {
  stop: number;
  origPage?: number;
  modPage?: number;
  label: string;
}

export interface FlowingViewResult {
  stops: number;
  pages: PagesView;
  stopHints: StopPageHint[];
}

export interface FlowingViewOptions {
  visualCount?: number;
  onInspectOriginalPage?: (hint: StopPageHint) => void;
}

const ROOT_CLASS = 'rl-docroot';
const PT_TO_PX = 96 / 72;

const FLOWING_CSS = `
:host { all: initial; visibility: inherit; display: block; contain: layout style; }
.${ROOT_CLASS} {
  display: block;
  position: relative;
  overflow: visible;
  contain: layout style;
  font-family: var(--rl-body-font, 'Liberation Serif', 'Gelasio', Georgia, serif);
  color: #1A1C20;
}
.page-container {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 0;
  padding: 0;
  margin: 0;
  background: transparent;
}
.page-box {
  flex: none;
  box-sizing: border-box;
  width: var(--rl-page-w, 816px);
  min-height: var(--rl-page-h, 1056px);
  padding: var(--rl-pad-t, 96px) var(--rl-pad-r, 96px) var(--rl-pad-b, 96px) var(--rl-pad-l, 96px);
  background: #FFFFFF;
  color: #1A1C20;
  zoom: var(--rl-zoom, 1);
  border-radius: 3px;
  font-family: var(--rl-body-font, 'Liberation Serif', 'Gelasio', Georgia, serif);
  font-size: var(--rl-body-size, 11pt);
  line-height: var(--rl-body-lh, 1.38);
  position: relative;
  overflow-wrap: break-word;
}
.page-box[hidden], .rl-pagelabel[hidden] { display: none !important; }
.rl-pagelabel {
  margin: 10px 0 26px;
  font: 400 14px/1.5 'Mona Sans', Arial, sans-serif;
  color: var(--rl-soft, #8B9099);
  text-align: center;
  user-select: none;
}
.rl-pagelabel:last-child { margin-bottom: 0; }
.rl-gap {
  box-sizing: border-box;
  width: min(100%, 520px);
  margin: 2px 0 28px;
  padding: 9px 16px;
  font: 400 15.5px/1.5 'Mona Sans', Arial, sans-serif;
  color: var(--rl-soft, #8B9099);
  text-align: center;
  user-select: none;
}
.rl-here { border-radius: 2px; box-shadow: 0 0 0 6px rgb(23 24 29 / .1); background-color: rgb(23 24 29 / .1); }
:is(.rl-cur, .rl-dialog-highlight) {
  border-radius: 2px;
  background-color: rgb(23 24 29 / .07) !important;
  box-shadow: 0 0 0 2px rgb(23 24 29 / .72);
}
:host(.rl-dark) .page-box { filter: invert(0.91) hue-rotate(180deg); }

.rl-cover-title { font-size: 19pt; font-weight: 700; margin: 0 0 18px; color: #111215; }
.rl-cover-meta { font-size: 10.5pt; margin: 0 0 6px; color: #2C2F36; }
.rl-cover-note { font-size: 10pt; font-style: italic; margin: 8px 0; color: #4A4F59; }
.rl-cover-verify {
  margin: 12px 0 18px;
  padding: 8px 12px;
  background: #EEF3F0;
  font-family: 'Mona Sans', Arial, sans-serif;
  font-size: 10pt;
  font-weight: 600;
  color: #1C6E54;
}
.rl-cover-h { font-size: 11.5pt; font-weight: 700; margin: 16px 0 6px; color: #111215; }
.rl-cover-legend { display: flex; flex-direction: column; gap: 4px; margin: 4px 0 12px; font-size: 10.5pt; }
.rl-cover-counts p { margin: 3px 0; font-size: 10.5pt; }

h2.rl-h { font-weight: 700; margin: 10pt 0 5pt; color: #111215; }
h2.rl-h1 { font-size: 14pt; }
h2.rl-h2 { font-size: 12.5pt; }
h2.rl-h3 { font-size: var(--rl-body-size, 11pt); }
p.rl-p { margin: 0 0 7pt; }
table.rl-tbl { width: 100%; border-collapse: collapse; margin: 6pt 0 10pt; font-size: inherit; line-height: inherit; }
table.rl-tbl td { border: 1px solid #C9CDD4; padding: 4pt 7pt; vertical-align: top; }
.rl-fn-sep { border: 0; border-top: 1px solid #B5B9C2; margin: 18px 0 10px; width: 40%; }
.rl-fn-title { font-size: 12pt; font-weight: 700; margin: 0 0 8px; color: #2C2F36; }
.rl-fn-p { font-size: 9.8pt; line-height: 1.4; margin: 0 0 6px; color: #2C2F36; }

.rl-ins { color: #0000FF; text-decoration: underline; text-decoration-style: double; cursor: pointer; }
.rl-del { color: #FF0000; text-decoration: line-through; cursor: pointer; }
.rl-mvf { color: #008000; text-decoration: line-through; text-decoration-style: double; cursor: pointer; }
.rl-mvt { color: #008000; text-decoration: underline; text-decoration-style: double; cursor: pointer; }

.rl-inspect-pill {
  position: absolute;
  z-index: 40;
  min-height: 36px;
  padding: 0 16px;
  border-radius: 999px;
  border: 0;
  background: #17181D;
  color: #F4F1EE;
  font: 500 14.5px/1.3 'Mona Sans', Arial, sans-serif;
  cursor: pointer;
}
.rl-inspect-pill:hover { background: #212733; }
`;

interface DocLayout {
  pageWidthPt: number;
  pageHeightPt: number;
  padTopPt: number;
  padRightPt: number;
  padBottomPt: number;
  padLeftPt: number;
  bodyWidthPt: number;
  bodyHeightPt: number;
  bodyFamily: string;
  bodySizePt: number;
  bodyLineHeightPt: number;
}

type FlowItem =
  | { kind: 'block'; el: HTMLElement; hasChange: boolean }
  | { kind: 'table'; rows: Array<{ tr: HTMLTableRowElement; hasChange: boolean }> };

function clampNum(val: number | undefined, min: number, max: number, fallback: number): number {
  if (typeof val !== 'number' || !Number.isFinite(val)) return fallback;
  return Math.max(min, Math.min(max, val));
}

function cleanFontName(name: string): string {
  return name.replace(/["']/g, '').trim();
}

function fontStack(family: string): string {
  const clean = cleanFontName(family) || 'Liberation Serif';
  const standIn = standInFor(clean);
  const generic = /sans|arial|calibri|helvetica|arimo|carlito|verdana|tahoma|segoe/i.test(clean)
    ? 'sans-serif'
    : /mono|courier|consolas/i.test(clean)
      ? 'monospace'
      : 'serif';
  const fallbackFamily =
    generic === 'sans-serif'
      ? 'Liberation Sans'
      : generic === 'monospace'
        ? 'Liberation Mono'
        : 'Liberation Serif';
  const unique: string[] = [];
  for (const name of [clean, standIn, fallbackFamily]) {
    if (name && !unique.some((u) => u.toLowerCase() === name.toLowerCase())) {
      unique.push(name);
    }
  }
  return `${unique.map((n) => `'${n}'`).join(', ')}, ${generic}`;
}

function resolveDocLayout(typography: DocTypography | null | undefined): DocLayout {
  const pageWidthPt = clampNum(typography?.page_width_pt, 300, 1400, 612);
  const pageHeightPt = clampNum(typography?.page_height_pt, 400, 1800, 792);
  let padLeftPt = clampNum(typography?.margin_left_pt, 28, 144, 72);
  let padRightPt = clampNum(typography?.margin_right_pt, 28, 144, 72);
  let padTopPt = clampNum(typography?.margin_top_pt, 28, 144, 72);
  let padBottomPt = clampNum(typography?.margin_bottom_pt, 28, 144, 72);
  if (padLeftPt + padRightPt > pageWidthPt * 0.5) {
    const scale = (pageWidthPt * 0.5) / (padLeftPt + padRightPt);
    padLeftPt *= scale;
    padRightPt *= scale;
  }
  if (padTopPt + padBottomPt > pageHeightPt * 0.5) {
    const scale = (pageHeightPt * 0.5) / (padTopPt + padBottomPt);
    padTopPt *= scale;
    padBottomPt *= scale;
  }
  const bodyFamily = cleanFontName(typography?.body_font_family ?? '') || 'Liberation Serif';
  const bodySizePt = clampNum(typography?.body_font_size_pt, 8, 24, 11);
  const bodyLineHeightPt = clampNum(
    typography?.body_line_height_pt,
    bodySizePt * 1.12,
    bodySizePt * 2.2,
    bodySizePt * 1.38,
  );
  return {
    pageWidthPt,
    pageHeightPt,
    padTopPt,
    padRightPt,
    padBottomPt,
    padLeftPt,
    bodyWidthPt: pageWidthPt - padLeftPt - padRightPt,
    bodyHeightPt: pageHeightPt - padTopPt - padBottomPt,
    bodyFamily,
    bodySizePt,
    bodyLineHeightPt,
  };
}

function collectUsedFonts(diff: PdfCompareOutput, bodyFamily: string): string[] {
  const seen = new Set<string>([
    bodyFamily,
    'Liberation Serif',
    'Gelasio',
    'Liberation Sans',
    'Arimo',
  ]);
  for (const block of [...diff.body_blocks, ...diff.footnote_blocks]) {
    const groups = block.cells ? [...block.cells, block.hunks] : [block.hunks];
    for (const hunks of groups) {
      for (const h of hunks) {
        if (!h.runs) continue;
        for (const r of h.runs) {
          if (r.font_family) {
            const clean = cleanFontName(r.font_family);
            if (clean) seen.add(clean);
          }
        }
      }
    }
  }
  return [...seen];
}

function needsLeadingSpace(
  prevText: string,
  nextText: string,
  prevEndsOpenQuote: boolean,
  nextStartsCloseQuote: boolean,
): boolean {
  if (!prevText || !nextText) return false;
  if (prevEndsOpenQuote || nextStartsCloseQuote) return false;
  const last = prevText[prevText.length - 1]!;
  const first = nextText[0]!;
  if (/\s/.test(last) || /\s/.test(first)) return false;
  if (/^[,.;:!?%)\]}\u201D\u2019]/.test(first)) return false;
  if (/[([{\u201C'\u2018]$/.test(last)) return false;
  return true;
}

function appendStyledRuns(
  target: HTMLElement,
  text: string,
  runs: StyledRun[] | undefined,
  isHeading: boolean,
  blockFontSizePt: number,
  bodyFamily: string,
): void {
  if (!runs || runs.length === 0 || runs.map((r) => r.text).join('') !== text) {
    target.append(document.createTextNode(text));
    return;
  }
  for (const run of runs) {
    if (!run.text) continue;
    const sizeDiffers =
      typeof run.font_size === 'number' &&
      Number.isFinite(run.font_size) &&
      run.font_size > 4 &&
      Math.abs(run.font_size - blockFontSizePt) >= 0.4;
    const runFamily = run.font_family ? cleanFontName(run.font_family) : '';
    const familyDiffers =
      !!runFamily && runFamily.toLowerCase() !== bodyFamily.toLowerCase();
    const unboldHeading = isHeading && !run.bold;

    if (!sizeDiffers && !familyDiffers && !unboldHeading) {
      if (!run.bold && !run.italic) {
        target.append(document.createTextNode(run.text));
        continue;
      }
      if (isHeading && run.bold && !run.italic) {
        target.append(document.createTextNode(run.text));
        continue;
      }
      if (run.bold && !run.italic) {
        const strong = document.createElement('strong');
        strong.textContent = run.text;
        target.append(strong);
        continue;
      }
      if (run.italic && !run.bold) {
        const em = document.createElement('em');
        em.textContent = run.text;
        target.append(em);
        continue;
      }
    }

    const s = document.createElement('span');
    if (unboldHeading) s.style.fontWeight = '400';
    else if (run.bold) s.style.fontWeight = '700';
    if (run.italic) s.style.fontStyle = 'italic';
    if (sizeDiffers && run.font_size) s.style.fontSize = `${run.font_size}pt`;
    if (familyDiffers) s.style.fontFamily = fontStack(runFamily);
    s.textContent = run.text;
    target.append(s);
  }
}

function appendHunkRun(
  container: HTMLElement,
  hunks: DiffHunk[],
  isHeading: boolean,
  blockFontSizePt: number,
  bodyFamily: string,
  nextStop: () => number,
  stopHints: StopPageHint[],
  onInspect: (hint: StopPageHint, anchor: HTMLElement) => void,
): boolean {
  let hasChange = false;
  let prevRendered = '';
  let inDoubleQuote = false;

  for (let i = 0; i < hunks.length; i++) {
    const h = hunks[i]!;
    if (!h.text) continue;
    const prevEndsOpenQuote = inDoubleQuote && prevRendered.endsWith('"');
    const nextStartsCloseQuote = inDoubleQuote && h.text.startsWith('"');
    if (needsLeadingSpace(prevRendered, h.text, prevEndsOpenQuote, nextStartsCloseQuote)) {
      container.append(document.createTextNode(' '));
    }

    if (h.op === 'equal') {
      appendStyledRuns(container, h.text, h.runs, isHeading, blockFontSizePt, bodyFamily);
    } else {
      hasChange = true;
      const stopNum = nextStop();
      const origPage = h.orig_boxes[0]?.page;
      const modPage = h.mod_boxes[0]?.page;
      const hint: StopPageHint = {
        stop: stopNum,
        origPage,
        modPage,
        label: h.text.slice(0, 48),
      };
      stopHints.push(hint);

      const span = document.createElement('span');
      span.dataset.chg = String(stopNum);
      if (origPage) span.dataset.origPage = String(origPage);
      if (modPage) span.dataset.modPage = String(modPage);
      span.title = 'Click to inspect on Original Pages';
      span.className =
        h.op === 'insert'
          ? 'rl-ins'
          : h.op === 'delete'
            ? 'rl-del'
            : h.op === 'move_from'
              ? 'rl-mvf'
              : 'rl-mvt';
      appendStyledRuns(span, h.text, h.runs, isHeading, blockFontSizePt, bodyFamily);
      span.addEventListener('click', () => {
        if (window.getSelection()?.toString()) return;
        onInspect(hint, span);
      });
      container.append(span);
    }

    const qCount = (h.text.match(/"/g) ?? []).length;
    if (qCount % 2 === 1) inDoubleQuote = !inDoubleQuote;
    prevRendered = h.text;
  }

  return hasChange;
}

function applyBlockStyle(
  el: HTMLElement,
  block: RenderedRedlineBlock,
  layout: DocLayout,
  isFootnote: boolean,
): number {
  const effSizePt =
    typeof block.font_size_pt === 'number' &&
    Number.isFinite(block.font_size_pt) &&
    block.font_size_pt > 4 &&
    block.font_size_pt <= 48
      ? block.font_size_pt
      : isFootnote
        ? Math.max(8.5, layout.bodySizePt - 1.5)
        : layout.bodySizePt;

  if (block.font_size_pt && Number.isFinite(block.font_size_pt) && block.font_size_pt > 4 && block.font_size_pt <= 48) {
    el.style.fontSize = `${block.font_size_pt}pt`;
  }
  if (block.line_height_pt && Number.isFinite(block.line_height_pt) && block.line_height_pt > 4) {
    const lhPt = Math.max(effSizePt * 1.12, Math.min(effSizePt * 2.5, block.line_height_pt));
    el.style.lineHeight = `${lhPt.toFixed(1)}pt`;
  }
  if (block.kind !== 'TableRow') {
    const textLen = block.hunks.reduce((s, h) => s + h.text.length, 0);
    if (block.align === 'center' || block.align === 'right' || block.align === 'left') {
      el.style.textAlign = block.align;
    } else if (block.align === 'justify' && block.kind !== 'Heading' && textLen >= 45) {
      el.style.textAlign = 'justify';
    }
    const indentLeft = clampNum(block.indent_left_pt, 0, layout.bodyWidthPt * 0.55, 0);
    if (indentLeft > 0.5) {
      el.style.marginLeft = `${indentLeft.toFixed(1)}pt`;
    }
    const firstLine = clampNum(
      block.first_line_indent_pt,
      -indentLeft,
      layout.bodyWidthPt * 0.45,
      0,
    );
    if (Math.abs(firstLine) > 0.5) {
      el.style.textIndent = `${firstLine.toFixed(1)}pt`;
    }
    if (typeof block.space_before_pt === 'number' && Number.isFinite(block.space_before_pt) && block.space_before_pt > 0.5) {
      el.style.marginTop = `${Math.min(36, block.space_before_pt).toFixed(1)}pt`;
    }
    if (typeof block.space_after_pt === 'number' && Number.isFinite(block.space_after_pt) && block.space_after_pt >= 0) {
      el.style.marginBottom = `${Math.max(2, Math.min(36, block.space_after_pt)).toFixed(1)}pt`;
    }
  }
  return effSizePt;
}

function buildBlockElement(
  block: RenderedRedlineBlock,
  isFootnote: boolean,
  layout: DocLayout,
  nextStop: () => number,
  stopHints: StopPageHint[],
  onInspect: (hint: StopPageHint, anchor: HTMLElement) => void,
): { el: HTMLElement; hasChange: boolean } {
  const isHeading = !isFootnote && block.kind === 'Heading';
  if (block.kind === 'TableRow') {
    const tr = document.createElement('tr');
    const effSize = applyBlockStyle(tr, block, layout, isFootnote);
    const cellGroups = block.cells && block.cells.length > 0 ? block.cells : [block.hunks];
    let hasChange = false;
    for (const cellHunks of cellGroups) {
      const td = document.createElement('td');
      if (appendHunkRun(td, cellHunks, false, effSize, layout.bodyFamily, nextStop, stopHints, onInspect)) {
        hasChange = true;
      }
      tr.append(td);
    }
    return { el: tr, hasChange };
  }

  let el: HTMLElement;
  if (isFootnote) {
    el = document.createElement('p');
    el.className = 'rl-fn-p';
  } else if (isHeading) {
    const lvl = Math.max(1, Math.min(3, block.level ?? 1));
    el = document.createElement('h2');
    el.className = `rl-h rl-h${lvl}`;
  } else {
    el = document.createElement('p');
    el.className = 'rl-p';
  }

  const effSize = applyBlockStyle(el, block, layout, isFootnote);
  const hasChange = appendHunkRun(
    el,
    block.hunks,
    isHeading,
    effSize,
    layout.bodyFamily,
    nextStop,
    stopHints,
    onInspect,
  );
  return { el, hasChange };
}

function groupBlocksToFlowItems(
  blocks: RenderedRedlineBlock[],
  isFootnote: boolean,
  layout: DocLayout,
  nextStop: () => number,
  stopHints: StopPageHint[],
  onInspect: (hint: StopPageHint, anchor: HTMLElement) => void,
): FlowItem[] {
  const items: FlowItem[] = [];
  let activeRows: Array<{ tr: HTMLTableRowElement; hasChange: boolean }> | null = null;

  const flushTable = (): void => {
    if (activeRows && activeRows.length > 0) {
      items.push({ kind: 'table', rows: activeRows });
      activeRows = null;
    }
  };

  for (const block of blocks) {
    const built = buildBlockElement(block, isFootnote, layout, nextStop, stopHints, onInspect);
    // Insights finds its way back to a paragraph by this name (legal-insights-adapter.ts).
    built.el.dataset.block = `${isFootnote ? 'footnote' : 'body'}-${block.id}`;
    if (block.kind === 'TableRow' && !isFootnote) {
      if (!activeRows) activeRows = [];
      activeRows.push({ tr: built.el as HTMLTableRowElement, hasChange: built.hasChange });
    } else {
      flushTable();
      items.push({ kind: 'block', ...built });
    }
  }
  flushTable();
  return items;
}

function buildCoverBox(diff: PdfCompareOutput, meta: PdfExportMeta, visualCount?: number): HTMLElement {
  const box = document.createElement('div');
  box.className = 'page-box rl-cover';
  box.dataset.page = '1';

  const title = document.createElement('h1');
  title.className = 'rl-cover-title';
  title.textContent = 'Comparison of documents';
  box.append(title);

  const metaLines = [
    `Original: ${meta.originalName}`,
    `Modified: ${meta.modifiedName}`,
    `Compared: ${meta.comparedAt}`,
  ];
  for (const text of metaLines) {
    const p = document.createElement('p');
    p.className = 'rl-cover-meta';
    p.textContent = text;
    box.append(p);
  }

  if (meta.trackedChangesIn) {
    const p = document.createElement('p');
    p.className = 'rl-cover-note';
    p.textContent =
      meta.trackedChangesIn === 'original'
        ? 'The original document contained tracked changes and was compared as if all were accepted.'
        : 'The modified document contained tracked changes and was compared as if all were accepted.';
    box.append(p);
  }

  const verify = document.createElement('div');
  verify.className = 'rl-cover-verify';
  verify.textContent = 'Verification: Character Coverage Verified (Layout Reconstructed)';
  box.append(verify);

  const legH = document.createElement('h2');
  legH.className = 'rl-cover-h';
  legH.textContent = 'Legend';
  box.append(legH);

  const legend = document.createElement('div');
  legend.className = 'rl-cover-legend';
  const items: Array<[string, string]> = [
    ['rl-ins', 'Inserted text — blue, double underline'],
    ['rl-del', 'Deleted text — red, strikethrough'],
    ['rl-mvf', 'Moved from — green, double strikethrough'],
    ['rl-mvt', 'Moved to — green, double underline'],
  ];
  for (const [cls, desc] of items) {
    const row = document.createElement('div');
    const sample = document.createElement('span');
    sample.className = cls;
    sample.dataset.legend = 'true';
    sample.textContent = desc;
    row.append(sample);
    legend.append(row);
  }
  box.append(legend);

  const cntH = document.createElement('h2');
  cntH.className = 'rl-cover-h';
  cntH.textContent = 'Change summary';
  box.append(cntH);

  const counts = document.createElement('div');
  counts.className = 'rl-cover-counts';
  const lines = [
    `Insertions: ${diff.counts.insertions}`,
    `Deletions: ${diff.counts.deletions}`,
    `Moves: ${diff.counts.moves}`,
  ];
  if (typeof visualCount === 'number') {
    lines.push(`Visual differences: ${visualCount}`);
  }
  for (const line of lines) {
    const p = document.createElement('p');
    p.textContent = line;
    counts.append(p);
  }
  box.append(counts);

  return box;
}

export async function renderFlowingRedlineView(
  host: HTMLElement,
  diff: PdfCompareOutput,
  meta: PdfExportMeta,
  options: FlowingViewOptions = {},
): Promise<FlowingViewResult> {
  const root = host.shadowRoot ?? host.attachShadow({ mode: 'open' });
  host.style.removeProperty('--rl-zoom');

  const layout = resolveDocLayout(diff.typography);
  const usedFonts = collectUsedFonts(diff, layout.bodyFamily);
  await provideFonts(usedFonts).catch(() => undefined);

  const styleEl = document.createElement('style');
  styleEl.textContent = FLOWING_CSS;

  const docRoot = document.createElement('div');
  docRoot.className = ROOT_CLASS;
  docRoot.style.setProperty('--rl-page-w', `${(layout.pageWidthPt * PT_TO_PX).toFixed(1)}px`);
  docRoot.style.setProperty('--rl-page-h', `${(layout.pageHeightPt * PT_TO_PX).toFixed(1)}px`);
  docRoot.style.setProperty('--rl-pad-t', `${(layout.padTopPt * PT_TO_PX).toFixed(1)}px`);
  docRoot.style.setProperty('--rl-pad-r', `${(layout.padRightPt * PT_TO_PX).toFixed(1)}px`);
  docRoot.style.setProperty('--rl-pad-b', `${(layout.padBottomPt * PT_TO_PX).toFixed(1)}px`);
  docRoot.style.setProperty('--rl-pad-l', `${(layout.padLeftPt * PT_TO_PX).toFixed(1)}px`);
  docRoot.style.setProperty('--rl-body-font', fontStack(layout.bodyFamily));
  docRoot.style.setProperty('--rl-body-size', `${layout.bodySizePt.toFixed(1)}pt`);
  docRoot.style.setProperty('--rl-body-lh', `${layout.bodyLineHeightPt.toFixed(1)}pt`);

  const pageContainer = document.createElement('div');
  pageContainer.className = 'page-container';
  docRoot.append(pageContainer);

  let inspectPill: HTMLButtonElement | null = null;
  const hidePill = (): void => {
    inspectPill?.remove();
    inspectPill = null;
  };
  const showInspectPill = (hint: StopPageHint, anchor: HTMLElement): void => {
    hidePill();
    if (!options.onInspectOriginalPage) return;
    const pill = document.createElement('button');
    pill.type = 'button';
    pill.className = 'rl-inspect-pill';
    pill.textContent = 'Inspect on Original Page';
    const rootRect = docRoot.getBoundingClientRect();
    const rect = anchor.getBoundingClientRect();
    const maxLeft = Math.max(8, docRoot.clientWidth - 196);
    const left = Math.max(8, Math.min(maxLeft, rect.left - rootRect.left));
    const above = rect.top - rootRect.top - 34;
    const top = above >= 8 ? above : rect.bottom - rootRect.top + 6;
    pill.style.left = `${left}px`;
    pill.style.top = `${top}px`;
    pill.addEventListener('click', (ev) => {
      ev.stopPropagation();
      hidePill();
      options.onInspectOriginalPage?.(hint);
    });
    docRoot.append(pill);
    inspectPill = pill;
  };
  docRoot.addEventListener('click', (ev) => {
    const target = ev.target as HTMLElement | null;
    if (!target?.closest('[data-chg]') && !target?.closest('.rl-inspect-pill')) {
      hidePill();
    }
  });

  let stopCounter = 0;
  const nextStop = (): number => ++stopCounter;
  const stopHints: StopPageHint[] = [];

  const flowItems = groupBlocksToFlowItems(
    diff.body_blocks,
    false,
    layout,
    nextStop,
    stopHints,
    showInspectPill,
  );

  if (diff.footnote_blocks.length > 0) {
    const sep = document.createElement('hr');
    sep.className = 'rl-fn-sep';
    const fnTitle = document.createElement('h2');
    fnTitle.className = 'rl-fn-title';
    fnTitle.textContent = 'Footnotes';
    flowItems.push(
      { kind: 'block', el: sep, hasChange: false },
      { kind: 'block', el: fnTitle, hasChange: false },
    );
    flowItems.push(
      ...groupBlocksToFlowItems(
        diff.footnote_blocks,
        true,
        layout,
        nextStop,
        stopHints,
        showInspectPill,
      ),
    );
  }

  root.replaceChildren(styleEl, docRoot);

  // Build cover page + paginate flowing items based on measured heights inside shadowRoot
  const coverBox = buildCoverBox(diff, meta, options.visualCount);
  const allBoxes: { box: HTMLElement; hasChange: boolean }[] = [{ box: coverBox, hasChange: false }];

  const measureBox = document.createElement('div');
  measureBox.className = 'page-box';
  measureBox.style.position = 'absolute';
  measureBox.style.left = '-9999px';
  measureBox.style.top = '0';
  measureBox.style.visibility = 'hidden';
  measureBox.style.minHeight = '0';
  measureBox.style.height = 'auto';
  measureBox.style.padding = '1px var(--rl-pad-r, 96px) 1px var(--rl-pad-l, 96px)';
  measureBox.innerHTML = '<span>Ag</span><strong>Ag</strong><em>Ag</em>';
  docRoot.append(measureBox);

  await fontsSettled(() => void measureBox.offsetHeight, 2500);

  const MAX_BODY_HEIGHT_PX = Math.max(240, Math.round(layout.bodyHeightPt * PT_TO_PX));
  let currentPage = document.createElement('div');
  currentPage.className = 'page-box';
  let currentHeight = 0;
  let currentChanged = false;

  const pushPage = (): void => {
    allBoxes.push({ box: currentPage, hasChange: currentChanged });
    currentPage = document.createElement('div');
    currentPage.className = 'page-box';
    currentHeight = 0;
    currentChanged = false;
  };

  if (flowItems.length === 0) {
    const emptyNote = document.createElement('p');
    emptyNote.className = 'rl-p';
    emptyNote.textContent = '(No body text extracted — see Original Pages for visual comparison.)';
    currentPage.append(emptyNote);
    allBoxes.push({ box: currentPage, hasChange: false });
  } else {
    for (const item of flowItems) {
      if (item.kind === 'block') {
        measureBox.replaceChildren(item.el);
        const itemH = Math.max(14, measureBox.scrollHeight - 2 + 2);
        if (currentPage.childElementCount > 0 && currentHeight + itemH > MAX_BODY_HEIGHT_PX) {
          pushPage();
        }
        currentPage.append(item.el);
        currentHeight += itemH;
        if (item.hasChange) currentChanged = true;
      } else {
        let activeTable = document.createElement('table');
        activeTable.className = 'rl-tbl';
        let activeTbody = document.createElement('tbody');
        activeTable.append(activeTbody);
        let tableAdded = false;

        for (const row of item.rows) {
          const probeTbl = document.createElement('table');
          probeTbl.className = 'rl-tbl';
          probeTbl.style.margin = '0';
          const probeBody = document.createElement('tbody');
          probeBody.append(row.tr);
          probeTbl.append(probeBody);
          measureBox.replaceChildren(probeTbl);
          const pureRowH = Math.max(18, measureBox.scrollHeight - 2);
          const neededH = pureRowH + (tableAdded ? 0 : 18);

          if (currentPage.childElementCount > 0 && currentHeight + neededH > MAX_BODY_HEIGHT_PX) {
            pushPage();
            activeTable = document.createElement('table');
            activeTable.className = 'rl-tbl';
            activeTbody = document.createElement('tbody');
            activeTable.append(activeTbody);
            tableAdded = false;
          }

          activeTbody.append(row.tr);
          if (!tableAdded) {
            currentPage.append(activeTable);
            tableAdded = true;
            currentHeight += 18;
          }
          currentHeight += pureRowH;
          if (row.hasChange) currentChanged = true;
        }
      }
    }
    if (currentPage.childElementCount > 0) {
      allBoxes.push({ box: currentPage, hasChange: currentChanged });
    }
  }
  measureBox.remove();

  const changed: number[] = [];
  allBoxes.forEach(({ box, hasChange }, idx) => {
    const pageNum = idx + 1;
    box.dataset.page = String(pageNum);
    pageContainer.append(box);
    const label = document.createElement('div');
    label.className = 'rl-pagelabel';
    label.textContent = `page ${pageNum} of ${allBoxes.length}`;
    pageContainer.append(label);
    if (pageNum > 1 && hasChange) {
      changed.push(pageNum);
    }
  });

  return {
    stops: stopCounter,
    pages: { pages: allBoxes.length, changed, repeats: [] },
    stopHints,
  };
}
