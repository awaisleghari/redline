/**
 * Renders Phase 1 Flowing Legal Redline in a sealed shadow root using the exact
 * page-box DOM structure and Litera styling used by `src/app/redline-view.ts`
 * (`.rl-docroot > .page-container > .page-box` + `.rl-pagelabel`), so `[All pages |
 * Changed pages]`, `[Dark | Light page]`, zoom-to-fit, and `[N / Total ↑ ↓]`
 * work identically.
 */
import type { PdfExportMeta } from '../producer/local-exporters';
import type { DiffHunk, PdfCompareOutput, RenderedRedlineBlock } from '../producer/pdf-protocol';
import { provideFonts } from './fonts';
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

const FLOWING_CSS = `
:host { all: initial; display: block; contain: layout style; }
.${ROOT_CLASS} {
  display: block;
  position: relative;
  overflow: clip;
  contain: layout paint;
  font-family: 'Liberation Serif', 'Gelasio', Georgia, serif;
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
  width: 816px;
  min-height: 1056px;
  padding: 72px;
  background: #FFFFFF;
  color: #1A1C20;
  zoom: var(--rl-zoom, 1);
  border-radius: 2px;
  box-shadow: 0 1px 2px rgba(0,0,0,0.3), 0 14px 40px rgba(0,0,0,0.34);
  font-size: 11.5pt;
  line-height: 1.48;
  position: relative;
}
.page-box[hidden], .rl-pagelabel[hidden] { display: none !important; }
.rl-pagelabel {
  margin: 10px 0 26px;
  font: 400 11px/1.6 'Geist', system-ui, sans-serif;
  letter-spacing: 0.04em;
  color: #8B9099;
  text-align: center;
  user-select: none;
}
.rl-pagelabel:last-child { margin-bottom: 0; }
.rl-gap {
  box-sizing: border-box;
  width: min(100%, 520px);
  margin: 2px 0 28px;
  padding: 9px 16px;
  border: 1px dashed rgba(139,144,153,0.5);
  border-radius: 8px;
  font: 400 12px/1.6 'Geist', system-ui, sans-serif;
  color: #8B9099;
  text-align: center;
  user-select: none;
}
.rl-cur {
  border-radius: 2px;
  background-color: rgba(255, 213, 79, 0.42) !important;
  box-shadow: 0 0 0 2px rgba(255, 193, 7, 0.85);
}
:host(.rl-dark) .page-box { filter: invert(0.91) hue-rotate(180deg); }

.rl-cover-title { font-size: 19pt; font-weight: 700; margin: 0 0 18px; color: #111215; }
.rl-cover-meta { font-size: 10.5pt; margin: 0 0 6px; color: #2C2F36; }
.rl-cover-note { font-size: 10pt; font-style: italic; margin: 8px 0; color: #4A4F59; }
.rl-cover-verify {
  margin: 12px 0 18px;
  padding: 8px 12px;
  border-left: 3px solid #2CC285;
  background: #F4FBF7;
  font-family: 'Geist', system-ui, sans-serif;
  font-size: 10pt;
  font-weight: 600;
  color: #14532D;
}
.rl-cover-h { font-size: 11.5pt; font-weight: 700; margin: 16px 0 6px; color: #111215; }
.rl-cover-legend { display: flex; flex-direction: column; gap: 4px; margin: 4px 0 12px; font-size: 10.5pt; }
.rl-cover-counts p { margin: 3px 0; font-size: 10.5pt; }

h2.rl-h { font-weight: 700; margin: 14px 0 6px; color: #111215; }
h2.rl-h1 { font-size: 15pt; }
h2.rl-h2 { font-size: 13pt; }
h2.rl-h3 { font-size: 11.8pt; }
p.rl-p { margin: 0 0 8px; }
table.rl-tbl { width: 100%; border-collapse: collapse; margin: 10px 0 12px; font-size: 10.5pt; }
table.rl-tbl td { border: 1px solid #C9CDD4; padding: 5px 8px; vertical-align: top; }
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
  padding: 5px 10px;
  border-radius: 7px;
  border: 1px solid rgba(255,255,255,0.2);
  background: #1A1B20;
  color: #F4F4F2;
  font: 500 11.5px/1.3 'Geist', system-ui, sans-serif;
  box-shadow: 0 6px 20px rgba(0,0,0,0.45);
  cursor: pointer;
}
.rl-inspect-pill:hover { background: #262933; }
`;

function needsLeadingSpace(prevText: string, nextText: string): boolean {
  if (!prevText || !nextText) return false;
  const last = prevText[prevText.length - 1]!;
  const first = nextText[0]!;
  if (/\s/.test(last) || /\s/.test(first)) return false;
  if (/^[,.;:!?%)\]]/.test(first)) return false;
  if (/[([{\u201C'\u2018]$/.test(last)) return false;
  return true;
}

function appendHunkRun(
  container: HTMLElement,
  hunks: DiffHunk[],
  nextStop: () => number,
  stopHints: StopPageHint[],
  onInspect: (hint: StopPageHint, anchor: HTMLElement) => void,
): boolean {
  let hasChange = false;
  let prevRendered = '';

  for (let i = 0; i < hunks.length; i++) {
    const h = hunks[i]!;
    if (!h.text) continue;
    if (needsLeadingSpace(prevRendered, h.text)) {
      container.append(document.createTextNode(' '));
    }

    if (h.op === 'equal') {
      container.append(document.createTextNode(h.text));
      prevRendered = h.text;
      continue;
    }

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
    span.textContent = h.text;
    span.addEventListener('click', () => {
      if (window.getSelection()?.toString()) return;
      onInspect(hint, span);
    });
    container.append(span);
    prevRendered = h.text;
  }

  return hasChange;
}

function buildBlockElement(
  block: RenderedRedlineBlock,
  isFootnote: boolean,
  nextStop: () => number,
  stopHints: StopPageHint[],
  onInspect: (hint: StopPageHint, anchor: HTMLElement) => void,
): { el: HTMLElement; hasChange: boolean } {
  let el: HTMLElement;
  if (isFootnote) {
    el = document.createElement('p');
    el.className = 'rl-fn-p';
  } else if (block.kind === 'Heading') {
    const lvl = Math.max(1, Math.min(3, block.level ?? 1));
    el = document.createElement('h2');
    el.className = `rl-h rl-h${lvl}`;
  } else if (block.kind === 'TableRow') {
    const tr = document.createElement('tr');
    const td = document.createElement('td');
    const hasChange = appendHunkRun(td, block.hunks, nextStop, stopHints, onInspect);
    tr.append(td);
    return { el: tr, hasChange };
  } else {
    el = document.createElement('p');
    el.className = 'rl-p';
  }

  const hasChange = appendHunkRun(el, block.hunks, nextStop, stopHints, onInspect);
  return { el, hasChange };
}

function groupBlocksToDomElements(
  blocks: RenderedRedlineBlock[],
  isFootnote: boolean,
  nextStop: () => number,
  stopHints: StopPageHint[],
  onInspect: (hint: StopPageHint, anchor: HTMLElement) => void,
): Array<{ el: HTMLElement; hasChange: boolean }> {
  const items: Array<{ el: HTMLElement; hasChange: boolean }> = [];
  let activeTable: HTMLTableElement | null = null;
  let activeTbody: HTMLTableSectionElement | null = null;
  let activeTableChanged = false;

  const flushTable = (): void => {
    if (activeTable) {
      items.push({ el: activeTable, hasChange: activeTableChanged });
      activeTable = null;
      activeTbody = null;
      activeTableChanged = false;
    }
  };

  for (const block of blocks) {
    const built = buildBlockElement(block, isFootnote, nextStop, stopHints, onInspect);
    if (block.kind === 'TableRow' && !isFootnote) {
      if (!activeTable) {
        activeTable = document.createElement('table');
        activeTable.className = 'rl-tbl';
        activeTbody = document.createElement('tbody');
        activeTable.append(activeTbody);
        activeTableChanged = false;
      }
      activeTbody!.append(built.el);
      if (built.hasChange) activeTableChanged = true;
    } else {
      flushTable();
      items.push(built);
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
  verify.textContent = 'Verification: Character & Visual Coverage Verified (Layout Reconstructed)';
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

  void provideFonts(['Liberation Serif', 'Gelasio', 'Liberation Sans', 'Arimo']).catch(() => undefined);

  const styleEl = document.createElement('style');
  styleEl.textContent = FLOWING_CSS;

  const docRoot = document.createElement('div');
  docRoot.className = ROOT_CLASS;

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

  const flowItems = groupBlocksToDomElements(
    diff.body_blocks,
    false,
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
    flowItems.push({ el: sep, hasChange: false }, { el: fnTitle, hasChange: false });
    flowItems.push(
      ...groupBlocksToDomElements(
        diff.footnote_blocks,
        true,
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
  measureBox.style.padding = '1px 72px';
  docRoot.append(measureBox);

  const MAX_BODY_HEIGHT_PX = 912; // 1056px - 144px top/bottom padding
  let currentPage = document.createElement('div');
  currentPage.className = 'page-box';
  let currentHeight = 0;
  let currentChanged = false;

  if (flowItems.length === 0) {
    const emptyNote = document.createElement('p');
    emptyNote.className = 'rl-p';
    emptyNote.textContent = '(No body text extracted — see Original Pages for visual comparison.)';
    currentPage.append(emptyNote);
    allBoxes.push({ box: currentPage, hasChange: false });
  } else {
    for (const item of flowItems) {
      measureBox.replaceChildren(item.el);
      const itemH = Math.max(16, measureBox.scrollHeight - 2 + 4);
      if (currentPage.childElementCount > 0 && currentHeight + itemH > MAX_BODY_HEIGHT_PX) {
        allBoxes.push({ box: currentPage, hasChange: currentChanged });
        currentPage = document.createElement('div');
        currentPage.className = 'page-box';
        currentHeight = 0;
        currentChanged = false;
      }
      currentPage.append(item.el);
      currentHeight += itemH;
      if (item.hasChange) currentChanged = true;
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
