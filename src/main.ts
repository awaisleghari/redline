/**
 * The workspace: two documents in, a checked redline out.
 *
 * Nothing here decides whether an output is right. The flow (src/app/flow.ts)
 * hands back a file only when the independent Checker has passed it, and this
 * page offers for download, and shows in the viewer, only files it was handed.
 */
import { ProducerError, runAnnotatedOriginalPdf, runChangedPages, runComparison, runPdf, runPdfComparison, type FlowResult, type PdfFlowResult } from './app/flow';
import { displayName, formatComparedAt } from './app/format';
import { Everything, REDLINE_VIEWS } from './app/everything';
import { cleanCopyWords } from './app/clean-copy-words';
import { Insights } from './app/insights';
import type { StopPageHint } from './app/pdf-flowing-view';
import type { OriginalLayout, OriginalPagesView } from './app/pdf-original-view';
import {
  linkStops,
  resolvePhase1Banner,
  resolvePhase1ExportAvailability,
} from './app/pdf-viewer-state';
import { wireTheme } from './app/theme';
import { buildRedline, clear, contentOf, extractViewerSnapshot, fit, layOut, measureStopPositions, showPages, type PagesView, type RedlineModel } from './app/redline-view';
import {
  estimateOcrRemainingSeconds,
  fileKindOf,
  invalidDocxMessage,
  pairKindFor,
  refusalForMeta,
  TRACKED_NOTICE,
  type FileKind,
  type PairKind,
} from './app/validate-meta';
import { OUTPUT_NAME, reportAsText, type CheckReport } from './checker/report';
import { pageBoxesOf } from './app/room-paint';
import { CheckerClient } from './checker/checker-client';
import { CompareClient } from './producer/compare-client';
import { PdfCompareClient } from './producer/pdf-compare-client';
import { PdfOcrClient } from './producer/pdf-ocr-client';
import type { IssuesListSummary } from './producer/legal-intel';
import type { PdfAnalysis, PdfCompareOutput, VisualDiffBox } from './producer/pdf-protocol';

function element<T extends HTMLElement>(id: string): T {
  const found = document.getElementById(id);
  if (!found) throw new Error(`missing element #${id}`);
  return found as T;
}
/** Show or hide anything, including the drawn icons (which are not HTML elements). */
const setHidden = (id: string, hidden: boolean): void => void document.getElementById(id)!.toggleAttribute('hidden', hidden);

type Role = 'original' | 'modified';
type RedlineFormat = 'pdf' | 'pdf-changed' | 'pdf-annotated' | 'static' | 'tracked';
/** Made beside the redline: a table of its changes for the reader's own use, and the modified draft without its hidden data. */
type OtherFormat = 'issues-docx' | 'issues-csv' | 'clean';
type Format = RedlineFormat | OtherFormat;
type Stage = 'idle' | 'loading' | 'done';
interface ChosenFile {
  file: File;
  kind: FileKind;
  bytes: Uint8Array;
  hasTrackedChanges: boolean;
  mainTextBytes: number;
  pageCount?: number;
}
const ROLES = ['original', 'modified'] as const;
const REDLINE_FORMATS = ['pdf', 'pdf-changed', 'pdf-annotated', 'static', 'tracked'] as const;
const OTHER_FORMATS = ['issues-docx', 'issues-csv', 'clean'] as const;
const FORMATS: readonly Format[] = [...REDLINE_FORMATS, ...OTHER_FORMATS];
const isOther = (which: Format): which is OtherFormat => (OTHER_FORMATS as readonly Format[]).includes(which);
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PDF_ENDPOINT = '/api/pdf';
/** The creating screen stays up at least this long, so it does not just flash. */
const MIN_CREATING_MS = 600;

const inputs = { original: element<HTMLInputElement>('original'), modified: element<HTMLInputElement>('modified') };
const chosen: { original?: ChosenFile; modified?: ChosenFile } = {};
const createButton = element<HTMLButtonElement>('create');
const createAgain = element<HTMLButtonElement>('create-again');
const status = element<HTMLParagraphElement>('status');
const flowError = element<HTMLParagraphElement>('flow-error');
const viewer = element<HTMLDivElement>('viewer');
const doc = element<HTMLDivElement>('doc');
const viewerMessage = element<HTMLParagraphElement>('viewer-message');
const downloadButton = element<HTMLButtonElement>('download');
const menu = element<HTMLDivElement>('download-menu');
const pdfStatus = element<HTMLParagraphElement>('pdf-status');
const checksToggle = element<HTMLButtonElement>('checks-toggle');
const counter = element<HTMLSpanElement>('change-counter');

const producer = new CompareClient();
const checker = new CheckerClient();
let pdfCompareClient: PdfCompareClient | undefined;
let pdfOcrClient: PdfOcrClient | undefined;
const getPdfCompareClient = (): PdfCompareClient => (pdfCompareClient ??= new PdfCompareClient());
const getPdfOcrClient = (): PdfOcrClient => (pdfOcrClient ??= new PdfOcrClient());
/** True while a comparison or a PDF is being made: the files cannot be changed and no second run can start. */
let running = false;
let stage: Stage = 'idle';

/** What the current comparison released. A file is here only if the Checker passed it. */
interface Released {
  pairKind: PairKind;
  tracked?: Uint8Array;
  staticRedline?: Uint8Array;
  pdf?: Uint8Array;
  /** The PDF was asked for and was withheld, or could not be made. */
  pdfFailed: boolean;
  /** The changed-pages PDF: the cover page of the PDF and the pages on which a change is marked. Here only if the Checker passed it. */
  changedPages?: Uint8Array;
  /**
   * Why the changed-pages PDF is not on offer: a check on it failed, no page has a change marked on it, or the
   * PDF it would be cut from may be missing text (a change in missing text marks no page, so its page would be left out).
   */
  changedPagesOff?: 'withheld' | 'none' | 'unsure';
  /** The redline holds at least one change (as counted on a static redline the Checker passed). */
  hasChanges: boolean;
  /** The changes are of formatting alone, and the issues list holds changes of wording. */
  issuesListEmpty?: boolean;
  diff?: PdfCompareOutput;
  visualBoxes?: VisualDiffBox[];
  ocrPageCount?: number;
  targetSide?: 'original' | 'modified';
  targetPdfBytes?: Uint8Array;
  details?: { originalName: string; modifiedName: string; comparedAt: string; trackedChangesIn?: 'original' | 'modified' };
  bannerText?: string;
  annotatedPdf?: Uint8Array;
  annotatedPdfFailed?: boolean;
}
let released: Released | undefined;
let model: RedlineModel | undefined;
/** The redline laid out as pages in the viewer, and which of them are shown. */
let pages: PagesView | undefined;
let pagesShown: 'all' | 'changed' = 'all';
let viewMode: 'flowing' | 'original' = 'flowing';
let origLayout: OriginalLayout = 'single';
let userZoom = 1;
let bannerDismissed = false;
let origStopNow = 0;
let flowingStopHints: StopPageHint[] = [];
/** Which stop on the original pages shows which change of the list, and the other way round. */
let links = linkStops([], []);
/** The change of the list that the current stop on the original pages shows; 0 if none does for certain. */
let origTells = 0;
let originalView: OriginalPagesView | undefined;
let toastTimer: number | undefined;
let pagesFilterSeq = 0;
let pagesFilterPending: 'all' | 'changed' | undefined;

const ZOOM_STEPS = [0.5, 0.75, 0.9, 1, 1.15, 1.3, 1.5, 1.75, 2.0];

function hasOriginalPages(): boolean {
  return !!released && released.pairKind !== 'docx-docx' && (released.ocrPageCount ?? 0) > 0;
}

function nextTwoFrames(): Promise<void> {
  return new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
}

function hideViewerBusy(): void {
  const el = document.getElementById('viewer-busy');
  if (el) el.hidden = true;
}

function showViewerBusy(title: string, subtitle = ''): void {
  const el = document.getElementById('viewer-busy');
  if (!el) return;
  const titleEl = document.getElementById('viewer-busy-title');
  const subEl = document.getElementById('viewer-busy-sub');
  if (titleEl) titleEl.textContent = title;
  if (subEl) {
    subEl.textContent = subtitle;
    subEl.hidden = !subtitle;
  }
  el.hidden = false;
}

function hideViewerToast(): void {
  if (toastTimer !== undefined) {
    window.clearTimeout(toastTimer);
    toastTimer = undefined;
  }
  const el = document.getElementById('viewer-toast');
  if (!el) return;
  el.hidden = true;
  el.replaceChildren();
}

function showViewerToast(
  message: string,
  opts: { spinner?: boolean; actionLabel?: string; onAction?: () => void; autoHideMs?: number } = {},
): void {
  const el = document.getElementById('viewer-toast');
  if (!el) return;
  if (toastTimer !== undefined) {
    window.clearTimeout(toastTimer);
    toastTimer = undefined;
  }
  el.replaceChildren();
  if (opts.spinner) {
    const spin = document.createElement('span');
    spin.className = 'rl-spin';
    spin.setAttribute('aria-hidden', 'true');
    el.append(spin);
  }
  const msg = document.createElement('span');
  msg.textContent = message;
  el.append(msg);
  if (opts.actionLabel && opts.onAction) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'rl-toast-btn';
    btn.textContent = opts.actionLabel;
    btn.addEventListener('click', () => opts.onAction?.());
    el.append(btn);
  }
  el.hidden = false;
  if (opts.autoHideMs && opts.autoHideMs > 0) {
    toastTimer = window.setTimeout(() => hideViewerToast(), opts.autoHideMs);
  }
}

function applyZoom(): void {
  const pct = `${Math.round(userZoom * 100)}%`;
  element('zoom-reset').textContent = pct;
  element<HTMLButtonElement>('zoom-out').disabled = userZoom <= ZOOM_STEPS[0]! + 0.001;
  element<HTMLButtonElement>('zoom-in').disabled = userZoom >= ZOOM_STEPS[ZOOM_STEPS.length - 1]! - 0.001;
  fit(doc, userZoom);
  // Original pages are as wide as a comfortable page, or as what the panel leaves free, whichever is less.
  const { paddingLeft, paddingRight } = getComputedStyle(viewer);
  const free = viewer.clientWidth - parseFloat(paddingLeft) - parseFloat(paddingRight);
  if (free > 0) viewer.style.setProperty('--rl-free', `${Math.floor(free)}px`);
  originalView?.setZoom(userZoom);
}

function stepZoom(dir: -1 | 1): void {
  const idx = ZOOM_STEPS.findIndex((s) => Math.abs(s - userZoom) < 0.02);
  let next = userZoom;
  if (idx >= 0) {
    next = ZOOM_STEPS[Math.max(0, Math.min(ZOOM_STEPS.length - 1, idx + dir))]!;
  } else if (dir > 0) {
    next = ZOOM_STEPS.find((s) => s > userZoom + 0.01) ?? ZOOM_STEPS[ZOOM_STEPS.length - 1]!;
  } else {
    next = [...ZOOM_STEPS].reverse().find((s) => s < userZoom - 0.01) ?? ZOOM_STEPS[0]!;
  }
  if (next === userZoom) return;
  userZoom = next;
  applyZoom();
}

const DEFAULT_PDF_NOTE =
  document.getElementById('pdf-note')?.textContent ??
  'Word files and the changed-pages PDF are offered only when every check on them passes; the full PDF is still offered with a notice if its text check flags anything. Making a PDF sends the static redline to our server, where it is deleted straight after conversion.';
const OTHER_NOTE = 'Made and checked in your browser. Nothing is sent anywhere, and the file is given to you only if it passes every check.';
const PDF_LOCAL_NOTE_DIGITAL =
  'All three files — the Flowing PDF, Changed-Pages PDF, and Static Word Redline — are created and verified privately in your browser. Nothing is sent to any server.';
const PDF_LOCAL_NOTE_OCR =
  'All four files — the Flowing PDF, Changed-Pages PDF, Annotated Original PDF, and Static Word Redline — are created and verified privately in your browser. Nothing is sent to any server.';
const DEFAULT_FOOTER_COPY =
  'Compared in your browser. Nothing is uploaded, except to make a PDF, which is deleted at once. No AI is used. ';
const PDF_LOCAL_FOOTER =
  'Compared in your browser. Nothing is uploaded — all PDFs and OCR stay on your device. No AI is used. ';

let cachedFooterNode: Node | undefined;
function setFooterPrivacyText(text: string): void {
  const foot = document.querySelector<HTMLElement>('.rl-foot');
  if (!foot) return;
  if (!cachedFooterNode || !cachedFooterNode.isConnected) {
    const walker = document.createTreeWalker(foot, NodeFilter.SHOW_TEXT);
    let cur = walker.nextNode();
    cachedFooterNode = undefined;
    while (cur) {
      if ((cur.textContent ?? '').includes('Compared in your browser.')) {
        cachedFooterNode = cur;
        break;
      }
      cur = walker.nextNode();
    }
  }
  if (cachedFooterNode) {
    cachedFooterNode.textContent = text;
  } else {
    foot.textContent = text;
  }
}

// ---------- small things remembered between visits ----------

function recall<T extends string>(key: string, allowed: readonly T[], fallback: T): T {
  try {
    const stored = localStorage.getItem(key);
    return allowed.includes(stored as T) ? (stored as T) : fallback;
  } catch {
    return fallback;
  }
}
function remember(key: string, value: string): void {
  try {
    localStorage.setItem(key, value);
  } catch {
    // Private browsing or storage switched off: the choice simply lasts for this visit.
  }
}
let redlineFormat: RedlineFormat = recall('redline.format', REDLINE_FORMATS, 'pdf');
let format: Format = redlineFormat;
// The page is the document's own, white, unless the reader asks for a dark one.
let paper = recall('redline.paper', ['dark', 'light'] as const, 'light');

// ---------- status and stages ----------

function say(state: string, text: string): void {
  status.dataset.state = state;
  status.textContent = text;
}

const baseName = (file: File): string => displayName(file.name).replace(/\.(docx?|pdf)$/i, '');
const sizeOf = (bytes: number): string => (bytes >= 1024 * 1024 ? `${(bytes / 1024 / 1024).toFixed(1)} MB` : `${Math.max(1, Math.round(bytes / 1024))} KB`);

function render(): void {
  const both = !!(chosen.original && chosen.modified);
  const done = stage === 'done';
  const loading = stage === 'loading';
  for (const role of ROLES) {
    const entry = chosen[role];
    const file = entry?.file;
    setHidden(`pick-${role}`, !!file);
    setHidden(`file-${role}`, !file);
    element(`name-${role}`).textContent = file ? baseName(file) : '';
    element(`name-${role}`).title = file ? displayName(file.name) : '';
    element(`kind-${role}`).textContent = entry?.kind ?? 'docx';
    element(`pages-${role}`).textContent =
      entry?.kind === 'pdf' && entry.pageCount
        ? ` · ${entry.pageCount} page${entry.pageCount === 1 ? '' : 's'}`
        : '';
    element(`size-${role}`).textContent = file ? sizeOf(file.size) : '';
    element<HTMLButtonElement>(`pick-${role}`).disabled = running;
    element<HTMLButtonElement>(`remove-${role}`).disabled = running;
    inputs[role].disabled = running;
  }
  createButton.hidden = done;
  createAgain.hidden = !done;
  createButton.disabled = !both || running || validating > 0;
  createAgain.disabled = !both || running || validating > 0;
  setHidden('create-spinner', !loading);
  setHidden('create-hint', loading);
  element('create-label').textContent = loading ? `creating redline${createCountdown ? ` · ${createCountdown}` : ''}` : 'create redline';
  element<HTMLButtonElement>('new-redline').disabled = running;

  const shown = done && !!model;
  element('viewer-title').textContent = stage === 'idle' || !chosen.modified ? 'new redline' : baseName(chosen.modified.file);
  setHidden('viewer-subtitle', !done);
  setHidden('viewer-tools', !shown);
  viewer.hidden = !shown;
  setHidden('idle', stage !== 'idle');
  setHidden('loading', !loading);
  setHidden('withheld', !(done && !model));
  setHidden('side-hint', stage !== 'idle');
  for (const id of ['section-export', 'section-checks']) setHidden(id, !done);
  if (!done) setHidden('section-changes', true);
  // The two drafts stand in the middle of the room until a comparison starts, then at the top of the list.
  const home = element(stage === 'idle' ? 'pair-idle' : 'pair-side');
  const pair = element('pair');
  if (pair.parentElement !== home) home.append(pair);
  if (!done) closeExport(false);
}

function setStage(next: Stage): void {
  stage = next;
  // On a phone the drawer would cover the sheets, the progress and Cancel.
  document.body.removeAttribute('data-drawer');
  render();
  if (next === 'idle') everything.empty();
  else if (next === 'loading') everything.working();
}

// ---------- the two documents ----------

/** Results on screen belong to the files they were made from: a new choice clears them. */
function clearResults(): void {
  insights.reset();
  released = undefined;
  model = undefined;
  pages = undefined;
  pagesShown = 'all';
  viewMode = 'flowing';
  origLayout = 'single';
  userZoom = 1;
  bannerDismissed = false;
  origStopNow = 0;
  origTells = 0;
  links = linkStops([], []);
  pagesFilterSeq += 1;
  pagesFilterPending = undefined;
  flowingStopHints = [];
  hideViewerBusy();
  hideViewerToast();
  element('zoom-reset').textContent = '100%';
  originalView?.destroy();
  originalView = undefined;
  doc.hidden = false;
  setHidden('card-formatting', false);
  setHidden('paper-switch', false);
  setHidden('view-mode-switch', true);
  setHidden('orig-layout-switch', true);
  setHidden('ocr-visual-banner', true);
  setHidden('pdf-original-host', true);
  menuItem('tracked').hidden = false;
  menuItem('pdf-annotated').hidden = true;
  element('pdf-note').textContent = DEFAULT_PDF_NOTE;
  setFooterPrivacyText(DEFAULT_FOOTER_COPY);
  reports = [];
  pdfNote = undefined;
  reportContext = undefined;
  clear(doc);
  const link = element<HTMLAnchorElement>('download-report');
  if (link.href) URL.revokeObjectURL(link.href);
  link.removeAttribute('href');
  link.hidden = true;
  for (const kind of ['static', 'tracked', 'pdf', 'changed', 'pdfcompare', 'annotated', 'issues', 'clean']) {
    element(`report-${kind}`).replaceChildren();
  }
  setHidden('group-static', false);
  setHidden('group-tracked', false);
  setHidden('group-pdf', true);
  setHidden('group-changed', true);
  setHidden('group-pdfcompare', true);
  setHidden('group-annotated', true);
  setHidden('group-issues', true);
  setHidden('group-clean', true);
  resetOptions();
  setHidden('tracked-notice', true);
  setHidden('viewer-warning', true);
  delete status.dataset.viewerEngine;
  delete status.dataset.viewerChecked;
  pdfStatus.textContent = '';
  pdfStatus.dataset.state = '';
  for (const id of ['withheld-note', 'withheld-notice', 'export-notice']) setHidden(id, true);
  flowError.hidden = true;
  flowError.textContent = '';
  setChecksOpen(false);
}

const choiceId = { original: 0, modified: 0 };
/** Files being read to see whether they can be compared. Nothing is created until each has its answer. */
let validating = 0;
async function choose(role: Role, file: File | undefined): Promise<void> {
  if (running) return;
  const id = ++choiceId[role];
  const problem = element(`error-${role}`);
  problem.hidden = true;
  problem.textContent = '';
  // A file that cannot be compared is refused here, in plain English, and not kept.
  let refusal: string | undefined;
  let entry: ChosenFile | undefined;
  validating++;
  render();
  renderExport();
  try {
    if (file) {
      refusal = refusalForMeta(file, role);
      if (!refusal) {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const kind = fileKindOf(file.name)!;
        if (kind === 'pdf') {
          const { inspectPdfUpload } = await import('./app/upload-inspect');
          const inspected = await inspectPdfUpload(bytes, role);
          if (!inspected.valid) refusal = inspected.refusal;
          else entry = { file, kind: 'pdf', bytes, hasTrackedChanges: false, mainTextBytes: bytes.length, pageCount: inspected.pageCount };
        } else {
          const inspected = await producer.inspectUpload(bytes);
          if (!inspected.valid) refusal = invalidDocxMessage(role);
          else entry = { file, kind: 'docx', bytes, hasTrackedChanges: inspected.hasTrackedChanges, mainTextBytes: inspected.mainTextBytes };
        }
      }
    }
  } catch {
    refusal = `${role === 'original' ? 'The original' : 'The modified document'} could not be read.`;
  } finally {
    validating--;
    render();
    renderExport();
  }
  if (id !== choiceId[role] || running) return;
  chosen[role] = refusal ? undefined : entry;
  clearResults();
  setStage('idle');
  if (refusal) {
    problem.textContent = refusal;
    problem.hidden = false;
  }
  // The status line speaks for both slots: a refusal stands until its own slot is put right.
  const standing = ROLES.map((one) => element(`error-${one}`)).find((message) => !message.hidden);
  say(standing ? 'refused' : '', standing?.textContent ?? '');
}

for (const role of ROLES) {
  const input = inputs[role];
  const zone = element(`slot-${role}`);
  element(`pick-${role}`).addEventListener('click', () => input.click());
  element(`remove-${role}`).addEventListener('click', () => {
    void choose(role, undefined).then(() => element(`pick-${role}`).focus());
  });
  input.addEventListener('change', () => {
    const file = input.files?.[0];
    input.value = '';
    if (file) void choose(role, file);
  });
  zone.addEventListener('dragover', (event) => {
    event.preventDefault();
    zone.classList.add('over');
  });
  zone.addEventListener('dragleave', () => zone.classList.remove('over'));
  zone.addEventListener('drop', (event) => {
    event.preventDefault();
    zone.classList.remove('over');
    const file = event.dataTransfer?.files[0];
    if (file) void choose(role, file);
  });
}
// A file dropped beside a slot must not replace the page with the file.
for (const type of ['dragover', 'drop']) window.addEventListener(type, (event) => event.preventDefault());

element('new-redline').addEventListener('click', () => {
  if (running) return;
  for (const role of ROLES) {
    choiceId[role]++;
    chosen[role] = undefined;
    element(`error-${role}`).hidden = true;
  }
  clearResults();
  setStage('idle');
  say('', '');
});

// ---------- downloads ----------

function save(data: Uint8Array | string, type: string, name: string): void {
  const url = URL.createObjectURL(new Blob([typeof data === 'string' ? data : data.slice().buffer], { type }));
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}

interface FormatCopy {
  title: string;
  sub: string;
  label: string;
}

const OTHER_FORMAT_COPY: Record<OtherFormat, FormatCopy> = {
  'issues-docx': { title: 'Issues list, Word', sub: 'A table of the changes, clause by clause', label: 'Download issues list, Word' },
  'issues-csv': { title: 'Issues list, spreadsheet', sub: 'The same table for Excel or Google Sheets', label: 'Download spreadsheet' },
  clean: { title: 'Clean copy, Word', sub: 'The modified draft without its hidden data', label: 'Download clean copy' },
};

const WORD_FORMAT_COPY: Record<Format, FormatCopy> = {
  ...OTHER_FORMAT_COPY,
  pdf: { title: 'PDF', sub: 'The full redline, with a cover page', label: 'Download PDF' },
  'pdf-changed': { title: 'PDF, changed pages', sub: 'The cover page and only the pages with changes', label: 'Download PDF, changed pages' },
  'pdf-annotated': { title: 'PDF, annotated original', sub: 'Your own PDF pages, marked up', label: 'Download PDF, annotated' },
  static: { title: 'Word, static redline', sub: 'Marked up, with no tracked changes inside', label: 'Download Word, static' },
  tracked: { title: 'Word, tracked changes', sub: 'Accept or reject each change in Word', label: 'Download Word, tracked' },
};

const PHASE1_FORMAT_COPY: Record<Format, FormatCopy> = {
  ...OTHER_FORMAT_COPY,
  pdf: { title: 'PDF, flowing redline', sub: 'Made locally in your browser', label: 'Download PDF, flowing' },
  'pdf-changed': { title: 'PDF, flowing, changed pages', sub: 'Cover page and flowing pages with changes', label: 'Download PDF, changed pages' },
  'pdf-annotated': { title: 'PDF, annotated original', sub: 'Your own PDF pages, marked up', label: 'Download PDF, annotated' },
  static: { title: 'Word, static redline', sub: 'Marked up, with no tracked changes inside', label: 'Download Word, static' },
  tracked: { title: 'Word, tracked changes', sub: 'Accept or reject each change in Word', label: 'Download Word, tracked' },
};

const WORD_FORMATS = ['pdf', 'pdf-changed', 'static', 'tracked'] as const;
const PHASE1_FORMATS = ['pdf', 'pdf-changed', 'pdf-annotated', 'static'] as const;
const PHASE1_DIGITAL_FORMATS = ['pdf', 'pdf-changed', 'static'] as const;

const menuItem = (which: Format): HTMLButtonElement => menu.querySelector<HTMLButtonElement>(`[data-format="${which}"]`)!;
const menuItemTitle = (item: HTMLButtonElement): HTMLElement | null => item.querySelector<HTMLElement>('.rl-itemlabel');

function visibleFormats(): readonly Format[] {
  const redline = !released || released.pairKind === 'docx-docx' ? WORD_FORMATS : hasOriginalPages() ? PHASE1_FORMATS : PHASE1_DIGITAL_FORMATS;
  return [...redline, ...OTHER_FORMATS.filter((which) => which !== 'clean' || chosen.modified?.kind === 'docx')];
}

/** A format whose checks failed is not offered. The PDF is made from the static redline, so it needs that one's checks too. */
function blocked(which: Format): boolean {
  if (!released) return true;
  // The clean copy is made from the reader's own file: whether the redline passed does not matter to it.
  if (which === 'clean') return chosen.modified?.kind !== 'docx';
  if (isOther(which)) return !released.staticRedline || !released.hasChanges || !model || !!released.issuesListEmpty;
  if (released.pairKind !== 'docx-docx') {
    if (which === 'tracked') return true;
    const avail = resolvePhase1ExportAvailability({
      hasChanges: released.hasChanges,
      visualCount: 0,
      hasOcr: hasOriginalPages(),
      hasStaticDocx: !!released.staticRedline,
      hasFlowingPdf: !!released.pdf && !released.pdfFailed,
      changedPagesWithheld: released.changedPagesOff !== undefined,
      annotatedWithheld: released.annotatedPdfFailed,
    });
    return !avail[which].enabled;
  }
  if (which === 'pdf-annotated') return true;
  if (which === 'tracked') return !released.tracked;
  if (which === 'static') return !released.staticRedline;
  if (which === 'pdf-changed') return !released.staticRedline || released.pdfFailed || !released.hasChanges || released.changedPagesOff !== undefined;
  return !released.staticRedline || released.pdfFailed;
}
/** Why a format is not offered, in a few words. */
function whyBlocked(which: Format): string {
  if (which === 'clean') return 'Not offered: the comparison was withheld';
  if (isOther(which)) {
    if (released?.issuesListEmpty) return 'Not offered: only formatting changed';
    return released?.staticRedline && !released.hasChanges ? 'Not offered: the redline has no changes' : 'Not offered: a check failed';
  }
  if (released && released.pairKind !== 'docx-docx' && which !== 'tracked') {
    if (which === 'pdf-changed' && released.changedPagesOff) {
      if (released.changedPagesOff === 'none') return 'Not offered: no page has a change marked on it';
      if (released.changedPagesOff === 'unsure') return 'Not offered: text may be missing from the PDF';
      return 'Not offered: a check failed';
    }
    const avail = resolvePhase1ExportAvailability({
      hasChanges: released.hasChanges,
      visualCount: 0,
      hasOcr: hasOriginalPages(),
      hasStaticDocx: !!released.staticRedline,
      hasFlowingPdf: !!released.pdf && !released.pdfFailed,
      changedPagesWithheld: released.changedPagesOff !== undefined,
      annotatedWithheld: released.annotatedPdfFailed,
    });
    return avail[which].reason ?? 'Not offered: a check failed';
  }
  if (which === 'pdf-changed' && released?.staticRedline && !released.pdfFailed) {
    if (!released.hasChanges) return 'Not offered: the redline has no changes';
    if (released.changedPagesOff === 'none') return 'Not offered: no page has a change marked on it';
    if (released.changedPagesOff === 'unsure') return 'Not offered: text may be missing from the PDF';
  }
  return 'Not offered: a check failed';
}
/** The format the main button downloads: the chosen one, or the first form of the redline that is offered. (With the redline withheld, a clean copy is given only to a reader who chooses it.) */
const offered = (): Format | undefined => {
  const allowed = visibleFormats();
  return allowed.includes(format) && !blocked(format) ? format : allowed.find((which) => !isOther(which) && !blocked(which));
};

let makingPdf = false;
let cuttingPages = false;
let annotatingPdf = false;
/** What the download button says while an issues list, a summary or a clean copy is being made. */
let preparing: string | undefined;
function renderExport(): void {
  // (A withheld comparison releases nothing; its report still says what kind it was.)
  const isPhase1 = released ? released.pairKind !== 'docx-docx' : reports[0]?.output === 'pdf-compare';
  const copyMap = isPhase1 ? PHASE1_FORMAT_COPY : WORD_FORMAT_COPY;
  menuItem('tracked').hidden = isPhase1;
  menuItem('pdf-annotated').hidden = !(isPhase1 && hasOriginalPages());
  setHidden('clean-head', !visibleFormats().includes('clean'));
  menuItem('clean').hidden = !visibleFormats().includes('clean');
  setFooterPrivacyText(isPhase1 ? PDF_LOCAL_FOOTER : DEFAULT_FOOTER_COPY);

  const current = offered();
  element('pdf-note').textContent = current && isOther(current)
    ? OTHER_NOTE
    : isPhase1
      ? (hasOriginalPages() ? PDF_LOCAL_NOTE_OCR : PDF_LOCAL_NOTE_DIGITAL)
      : DEFAULT_PDF_NOTE;
  setHidden('option-issues', current !== 'issues-docx' && current !== 'issues-csv');
  setHidden('option-summary', current !== 'pdf');
  setHidden('option-hidden', current !== 'clean');
  for (const id of ['add-summary', 'remove-hidden', 'issues-all', 'issues-material']) element<HTMLInputElement | HTMLButtonElement>(id).disabled = running;
  // With nothing chosen, the keyboard still comes to the first that can be.
  const reached = current ?? visibleFormats().find((which) => !blocked(which));
  for (const which of FORMATS) {
    const item = menuItem(which);
    const sub = item.querySelector<HTMLElement>('.rl-itemsub')!;
    const titleEl = menuItemTitle(item);
    if (titleEl) titleEl.textContent = copyMap[which].title;
    sub.dataset.sub = copyMap[which].sub;
    item.disabled = blocked(which);
    item.setAttribute('aria-checked', String(which === current));
    item.tabIndex = which === reached ? 0 : -1;
    sub.textContent = blocked(which) ? whyBlocked(which) : sub.dataset.sub!;
  }
  downloadButton.disabled = !current || running || validating > 0;
  const busy = makingPdf || cuttingPages || annotatingPdf || !!preparing;
  setHidden('download-icon', busy);
  setHidden('download-spinner', !busy);
  sayDownload(makingPdf
    ? `Preparing PDF${pdfCountdown ? ` · ${pdfCountdown}` : ''}`
    : cuttingPages
      ? 'Preparing changed pages'
      : annotatingPdf
        ? 'Preparing annotated PDF'
        : preparing ?? copyMap[current ?? format].label);
  downloadButton.dataset.format = current ?? '';
}

/** What the download button says. While a file is being made, the Export button says it too: the panel may be closed. */
function sayDownload(text: string): void {
  element('download-label').textContent = text;
  element('export-open').textContent = makingPdf || cuttingPages || annotatingPdf || preparing ? text : 'Export';
}

menu.addEventListener('keydown', (event) => {
  const items = visibleFormats().map(menuItem).filter((item) => !item.disabled);
  const at = items.indexOf(document.activeElement as HTMLButtonElement);
  if (event.key === 'ArrowDown') items[(at + 1) % items.length]?.focus();
  else if (event.key === 'ArrowUp') items[(at - 1 + items.length) % items.length]?.focus();
  else if (event.key === 'Home') items[0]?.focus();
  else if (event.key === 'End') items[items.length - 1]?.focus();
  else return;
  event.preventDefault();
  // As in any group of choices, the arrows choose as they move.
  (document.activeElement as HTMLButtonElement).click();
});
for (const which of FORMATS) {
  menuItem(which).addEventListener('click', () => {
    // While a file is being made, what is said under the button is about that file.
    if (blocked(which) || running) return;
    format = which;
    // The next comparison starts with a redline again: an internal list or another file is only ever asked for.
    if (!isOther(which)) {
      redlineFormat = which;
      remember('redline.format', which);
    }
    if (stage === 'done') sayNothing();
    renderExport();
    void countIssues();
  });
}

/** Said beside a PDF in which the Checker did not find all of the redline's text. */
const PDF_NOTE = 'Some text of the redline may be missing from this PDF. It was made directly from the static redline, which passed every check: where exact wording matters, rely on the Word files.';

/**
 * The one server step. Send the static redline the Checker passed to be converted, and offer the PDF that comes
 * back. The Checker checks that all of the redline's text is in the PDF; what it finds is shown, and does not hold the PDF back.
 */
async function makePdf(): Promise<void> {
  const current = released;
  const staticRedline = current?.staticRedline;
  if (!current || current.pairKind !== 'docx-docx' || !staticRedline || running || validating > 0 || current.pdf || current.pdfFailed) return;
  running = true;
  makingPdf = true;
  render();
  renderExport();
  pdfStatus.dataset.state = 'working';
  const stopClock = startPdfClock();
  try {
    const made = await runPdf(staticRedline, {
      convert: async (docx) => {
        // The converter is given a copy prepared for it in the worker (print-copy.ts); the comparison is with the redline itself.
        const copy = await producer.makePrintCopy(docx);
        const response = await fetch(PDF_ENDPOINT, { method: 'POST', headers: { 'Content-Type': DOCX }, body: new Blob([copy.slice().buffer], { type: DOCX }) });
        if (!response.ok) throw new Error((await response.text()).slice(0, 200) || `the server answered ${response.status}`);
        return new Uint8Array(await response.arrayBuffer());
      },
      check: (input) => checker.checkPdfComplete(input),
    });
    // The comparison may have been replaced while the PDF was being made.
    if (released !== current) return;
    if (!made.file) {
      // No PDF came back (the server was busy, or the connection dropped): it can be tried again.
      pdfStatus.dataset.state = 'error';
      pdfStatus.textContent = `${made.report.checks[0]?.failure?.message ?? 'The PDF could not be made.'} You can try again.`;
      return;
    }
    current.pdf = made.file;
    setHidden('group-pdf', false);
    reports = reports.filter((report) => report.output !== 'pdf');
    if (made.matched) {
      showReport('pdf', made.report);
      reports = [...reports, made.report];
      pdfNote = undefined;
      pdfStatus.textContent = 'The PDF is ready.';
    } else {
      showPdfNote();
      pdfNote = PDF_NOTE;
      // The changed-pages PDF is cut by the marks the PDF shows. Where text may be missing, so may a mark: it is not offered.
      current.changedPagesOff = 'unsure';
      pdfStatus.textContent = 'The PDF is ready. Some text may be missing from it: rely on the Word files where exact wording matters.';
    }
    pdfStatus.dataset.state = 'done';
    refreshReportLink();
    renderChecksSummary();
  } catch (error) {
    if (released === current) {
      pdfStatus.dataset.state = 'error';
      pdfStatus.textContent = `Something went wrong while making the PDF. (${error instanceof Error ? error.message : String(error)})`;
    }
  } finally {
    stopClock();
    running = false;
    makingPdf = false;
    render();
    renderExport();
  }
}

/**
 * The changed-pages PDF: the cover page of the PDF and the pages on which a change is marked, cut from the PDF here
 * in the browser (nothing more is sent anywhere). It is offered only if the Checker, reading both PDFs for itself,
 * finds every page with a marked change in it and every page of it true to the PDF.
 */
async function makeChangedPages(): Promise<void> {
  const current = released;
  if (!current?.staticRedline || !current.pdf || running || current.changedPages || current.changedPagesOff) return;
  const [staticRedline, pdf] = [current.staticRedline, current.pdf];
  running = true;
  cuttingPages = true;
  render();
  renderExport();
  pdfStatus.dataset.state = 'working';
  pdfStatus.textContent = 'Preparing the PDF of the changed pages.';
  showViewerBusy('Preparing changed-pages PDF…', 'Cutting only the pages with marked changes.');
  try {
    await nextTwoFrames();
    if (released !== current) return;
    const made = await runChangedPages(staticRedline, pdf, { cut: (file, redline) => producer.changedPages(file, redline), check: (input) => checker.checkChangedPages(input) });
    if (released !== current) return;
    if (made.none) {
      current.changedPagesOff = 'none';
      pdfStatus.dataset.state = 'note';
      pdfStatus.textContent = 'No page of the PDF has a change marked on it, so there is no changed-pages PDF to make. The full PDF is still offered.';
      hideViewerToast();
      return;
    }
    reports = [...reports.filter((report) => report.output !== 'changed-pages-pdf'), made.report];
    showReport('changed', made.report);
    setHidden('group-changed', false);
    refreshReportLink();
    renderChecksSummary();
    if (made.file && made.pages) {
      current.changedPages = made.file;
      pdfStatus.dataset.state = 'done';
      pdfStatus.textContent = `The PDF of the changed pages is ready: ${made.pages.kept} of the PDF's ${made.pages.total} pages.`;
      showViewerToast(`Changed-pages PDF ready (${made.pages.kept} of ${made.pages.total} pages)`, {
        autoHideMs: 2600,
      });
    } else {
      current.changedPagesOff = 'withheld';
      pdfStatus.dataset.state = 'error';
      pdfStatus.textContent = 'The PDF of the changed pages was withheld, because a check on it failed (see the checks). The full PDF is still offered.';
      setChecksOpen(true);
      hideViewerToast();
    }
  } catch (error) {
    if (released === current) {
      pdfStatus.dataset.state = 'error';
      pdfStatus.textContent = `Something went wrong while making the PDF of the changed pages. (${error instanceof Error ? error.message : String(error)})`;
      hideViewerToast();
    }
  } finally {
    if (released === current) hideViewerBusy();
    running = false;
    cuttingPages = false;
    render();
    renderExport();
  }
}

/**
 * How long the PDF usually takes, in seconds, for a redline of this much text. Measured on the converter under the
 * live server's limits (18 real contracts of 30,000 to 390,000 characters, 2 December 2026): about 4 seconds plus one
 * for every 12,000 characters, within a third either way; two more are allowed for the journey there and back.
 */
function pdfEstimateSeconds(characters: number): number {
  return Math.max(5, Math.round(6 + characters / 12_000));
}

/**
 * While the PDF is being made: a countdown. The download button reads "Preparing PDF · 6s" and counts down the
 * seconds the PDF usually takes for a document of this size; the line under it says the same once (so a screen
 * reader is told once, not every second). At nought the button says "almost done"; well past the estimate, the
 * line says the converter may be starting up. Returns how to stop.
 */
let pdfCountdown: string | undefined;
function startPdfClock(): () => void {
  const estimate = pdfEstimateSeconds(model?.characters ?? 0);
  const started = performance.now();
  pdfStatus.textContent = `Preparing the PDF: about ${estimate} seconds.`;
  let late = false;
  const tick = (): void => {
    const seconds = Math.floor((performance.now() - started) / 1000);
    const left = estimate - seconds;
    pdfCountdown = left > 0 ? `${left}s` : 'almost done';
    sayDownload(`Preparing PDF · ${pdfCountdown}`);
    if (!late && seconds > estimate * 1.5 + 3) {
      late = true;
      pdfStatus.textContent = 'Preparing the PDF. This is taking longer than usual: the converter may be starting up after a quiet spell.';
    }
  };
  tick();
  const timer = window.setInterval(tick, 1000);
  return () => {
    window.clearInterval(timer);
    pdfCountdown = undefined;
  };
}

async function makeAnnotatedPdf(): Promise<void> {
  const current = released;
  if (
    !current ||
    current.pairKind === 'docx-docx' ||
    !(current.ocrPageCount && current.ocrPageCount > 0) ||
    !current.targetPdfBytes ||
    !current.diff ||
    !current.details ||
    running ||
    validating > 0 ||
    current.annotatedPdf ||
    current.annotatedPdfFailed
  ) {
    return;
  }
  running = true;
  annotatingPdf = true;
  render();
  renderExport();
  pdfStatus.dataset.state = 'working';
  pdfStatus.textContent = 'Preparing the annotated original PDF in your browser.';
  showViewerBusy('Preparing annotated original PDF…', 'Drawing redline marks onto the scanned pages.');
  try {
    await nextTwoFrames();
    if (released !== current) return;
    const { buildAnnotatedOriginalPdf } = await import('./producer/local-exporters');
    const made = await runAnnotatedOriginalPdf(
      current.targetPdfBytes,
      current.diff,
      [],
      current.details,
      {
        buildAnnotated: (targetPdf, diff, visualBoxes, meta) =>
          buildAnnotatedOriginalPdf(targetPdf, diff, visualBoxes, meta),
        checkAnnotated: (input) => checker.checkAnnotatedOriginalPdf(input),
      },
      { targetSide: current.targetSide, visualChangeCount: undefined },
    );
    if (released !== current) return;
    reports = [...reports.filter((report) => report.output !== 'annotated-original-pdf'), made.report];
    showReport('annotated', made.report);
    setHidden('group-annotated', false);
    refreshReportLink();
    renderChecksSummary();
    if (made.file) {
      current.annotatedPdf = made.file;
      pdfStatus.dataset.state = 'done';
      pdfStatus.textContent = 'The annotated original PDF is ready.';
    } else {
      current.annotatedPdfFailed = true;
      pdfStatus.dataset.state = 'error';
      pdfStatus.textContent =
        'The annotated original PDF was withheld, because a check on it failed (see the checks).';
      setChecksOpen(true);
    }
  } catch (error) {
    if (released === current) {
      pdfStatus.dataset.state = 'error';
      pdfStatus.textContent = `Something went wrong while making the annotated PDF. (${error instanceof Error ? error.message : String(error)})`;
    }
  } finally {
    if (released === current) hideViewerBusy();
    running = false;
    annotatingPdf = false;
    render();
    renderExport();
  }
}

// ---------- the issues list, the summary and the clean copy ----------

const issuesFilter = (): 'all' | 'material' => (element('issues-material').getAttribute('aria-pressed') === 'true' ? 'material' : 'all');
function setIssuesFilter(filter: 'all' | 'material'): void {
  element('issues-all').setAttribute('aria-pressed', String(filter === 'all'));
  element('issues-material').setAttribute('aria-pressed', String(filter === 'material'));
}
/** Every comparison starts with nothing left out, nothing added, and a redline to download. */
function resetOptions(): void {
  format = redlineFormat;
  setIssuesFilter('all');
  element('issues-note').textContent = '';
  element<HTMLInputElement>('add-summary').checked = false;
  element<HTMLInputElement>('remove-hidden').checked = false;
}
function sayNothing(): void {
  pdfStatus.textContent = '';
  pdfStatus.dataset.state = '';
}

/** The issues list of this redline, or nothing if its changes could not be read. */
async function issuesList(current: Released): Promise<IssuesListSummary | undefined> {
  const found = await insights.found();
  if (!found || released !== current) return undefined;
  const { buildIssuesList } = await import('./producer/legal-intel');
  return buildIssuesList(found.doc, found.report, { filter: issuesFilter(), meta: found.doc.meta });
}
/** Says how much "Material only" leaves out, before anything is downloaded. */
async function countIssues(): Promise<void> {
  const current = released;
  const note = element('issues-note');
  if (!current || blocked('issues-docx')) return;
  const filter = issuesFilter();
  const list = await issuesList(current).catch(() => undefined);
  if (released !== current || filter !== issuesFilter()) return;
  if (list && !list.totalRows) {
    current.issuesListEmpty = true;
    renderExport();
    return;
  }
  const left = list?.skippedMinorRows ?? 0;
  const formatting = document.querySelector('#summary [data-count="formattingChanges"]')?.textContent;
  const restyled = current.pairKind === 'docx-docx' && formatting !== '0' ? ' Changes of formatting are not in it.' : '';
  note.textContent = !list
    ? ''
    : filter === 'all'
      ? `${list.totalRows} ${list.totalRows === 1 ? 'row' : 'rows'}, one for each clause whose words changed.${restyled}`
      : `${list.rows.length} of ${list.totalRows} rows. ${left ? `${left} left out, taken by fixed rules for punctuation, spacing or capitals only. See “All changes” before you rely on it.` : 'None is left out.'}`;
}
for (const filter of ['all', 'material'] as const) {
  element(`issues-${filter}`).addEventListener('click', () => {
    setIssuesFilter(filter);
    sayNothing();
    void countIssues();
  });
}
for (const id of ['add-summary', 'remove-hidden']) element(id).addEventListener('change', sayNothing);

/** Runs one of these in the browser, with the button saying so, and shows what went wrong if something does. */
async function prepare(words: string, what: string, work: (current: Released) => Promise<void>): Promise<void> {
  const current = released;
  if (!current || running || validating > 0) return;
  running = true;
  preparing = words;
  pdfStatus.dataset.state = 'working';
  pdfStatus.textContent = `${words}.`;
  render();
  renderExport();
  try {
    await nextTwoFrames();
    await work(current);
  } catch (error) {
    if (released === current) {
      pdfStatus.dataset.state = 'error';
      pdfStatus.textContent = `Something went wrong while making ${what}. (${error instanceof Error ? error.message : String(error)})`;
    }
  } finally {
    running = false;
    preparing = undefined;
    render();
    renderExport();
  }
}

function addReport(kind: 'issues' | 'clean', report: CheckReport): void {
  reports = [...reports.filter((one) => one.output !== report.output), report];
  showReport(kind, report);
  setHidden(`group-${kind}`, false);
  refreshReportLink();
  renderChecksSummary();
}

async function downloadIssuesList(as: 'docx' | 'csv'): Promise<void> {
  await prepare('Preparing issues list', 'the issues list', async (current) => {
    const summary = await issuesList(current);
    if (released !== current) return;
    if (!summary || !current.staticRedline) throw new Error('the changes could not be read');
    const [{ buildIssuesListDocx, buildIssuesListCsvBytes }, { runIssuesListExport }] = await Promise.all([import('./producer/legal-intel'), import('./app/issues-list-flow')]);
    const made = await runIssuesListExport(
      { staticRedlineDocx: current.staticRedline, originalName: summary.meta?.originalName ?? '', modifiedName: summary.meta?.modifiedName ?? '', format: as, summary },
      { buildDocx: buildIssuesListDocx, buildCsv: buildIssuesListCsvBytes, checkIssuesList: (input) => checker.checkIssuesList(input) },
    );
    if (released !== current) return;
    addReport('issues', made.report);
    const file = made[as];
    if (!file) {
      pdfStatus.dataset.state = 'error';
      pdfStatus.textContent = 'The issues list was withheld, because a check on it failed (see the checks). The redline is still offered.';
      setChecksOpen(true);
      return;
    }
    save(file, as === 'docx' ? DOCX : 'text/csv;charset=utf-8', `issues-list.${as}`);
    pdfStatus.dataset.state = 'done';
    pdfStatus.textContent = 'The issues list is ready.';
  });
}

async function downloadCleanCopy(): Promise<void> {
  const { modified } = chosen;
  if (modified?.kind !== 'docx') return;
  await prepare('Preparing clean copy', 'the clean copy', async (current) => {
    const { runScrubDocx } = await import('./app/scrub-flow');
    const made = await runScrubDocx(
      { originalDocx: modified.bytes, removeHiddenText: element<HTMLInputElement>('remove-hidden').checked },
      { scrubDocx: (bytes, options) => producer.scrubDocx(bytes, options), checkScrubbedDocx: (input) => checker.checkScrubbedDocx(input) },
    );
    if (released !== current) return;
    addReport('clean', made.checkReport);
    if (!made.docx) {
      pdfStatus.dataset.state = 'error';
      pdfStatus.textContent = 'The clean copy was withheld, because a check on it failed (see the checks). Your own file is not changed.';
      setChecksOpen(true);
      return;
    }
    save(made.docx, DOCX, 'clean-copy.docx');
    pdfStatus.dataset.state = 'told';
    pdfStatus.textContent = cleanCopyWords(made.scrubReport);
  });
}

/** The PDF as it is, or with the summary after its last page if that was asked for. The PDF kept here never has it. */
async function savePdf(current: Released, pdf: Uint8Array, name: string): Promise<void> {
  if (!element<HTMLInputElement>('add-summary').checked) {
    save(pdf, 'application/pdf', `${name}.pdf`);
    return;
  }
  await prepare('Adding the summary', 'the summary', async () => {
    const found = await insights.found();
    if (released !== current) return;
    if (!found) throw new Error('the changes could not be read');
    const { appendInsightsAppendixToPdf } = await import('./producer/legal-intel');
    const made = await appendInsightsAppendixToPdf(pdf, found.report, found.doc.meta);
    if (released !== current) return;
    save(made, 'application/pdf', `${name}-internal.pdf`);
    pdfStatus.dataset.state = 'done';
    pdfStatus.textContent = `The PDF is ready, with the summary after its last page.${pdfNote ? ` ${PDF_NOTE}` : ''}`;
  });
}

async function download(): Promise<void> {
  const which = offered();
  const current = released;
  if (!which || !current || running || validating > 0) return;
  if (which === 'clean') return downloadCleanCopy();
  if (which === 'issues-docx' || which === 'issues-csv') return downloadIssuesList(which === 'issues-csv' ? 'csv' : 'docx');
  if (current.pairKind !== 'docx-docx') {
    if (which === 'static' && current.staticRedline) save(current.staticRedline, DOCX, 'redline-static.docx');
    else if (which === 'pdf' && current.pdf) await savePdf(current, current.pdf, 'redline-flowing');
    else if (which === 'pdf-changed') {
      if (current.pdf && current.changedPagesOff === 'unsure') {
        pdfStatus.dataset.state = 'note';
        pdfStatus.textContent = 'The PDF of the changed pages is not offered.';
        renderExport();
        return;
      }
      if (current.pdf && !current.changedPages) await makeChangedPages();
      if (released === current && current.changedPages) save(current.changedPages, 'application/pdf', 'redline-changed-pages.pdf');
    } else if (which === 'pdf-annotated') {
      if (!current.annotatedPdf) await makeAnnotatedPdf();
      if (released === current && current.annotatedPdf) save(current.annotatedPdf, 'application/pdf', 'redline-annotated-original.pdf');
    }
    return;
  }

  if (which === 'tracked' && current.tracked) save(current.tracked, DOCX, 'redline-tracked-changes.docx');
  else if (which === 'static' && current.staticRedline) save(current.staticRedline, DOCX, 'redline-static.docx');
  else if (which === 'pdf') {
    if (!current.pdf) await makePdf();
    if (released === current && current.pdf) await savePdf(current, current.pdf, 'redline');
  } else if (which === 'pdf-changed') {
    // It is cut from the full PDF, which is made first if it has not been.
    if (!current.pdf) await makePdf();
    if (released === current && current.pdf && current.changedPagesOff === 'unsure') {
      pdfStatus.dataset.state = 'note';
      pdfStatus.textContent = 'The PDF of the changed pages is not offered, because some text may be missing from the PDF: the page of a change in that text could then be left out. The full PDF and the Word files are still offered.';
      renderExport();
      return;
    }
    if (released === current && current.pdf && !current.changedPages) await makeChangedPages();
    if (released === current && current.changedPages) save(current.changedPages, 'application/pdf', 'redline-changed-pages.pdf');
  }
}

// ---------- the checks ----------

const TICK = '<svg width="14" height="14" viewBox="0 0 14 14" role="img" aria-label="Passed"><path d="M3 7.25 5.75 10 11 4.25" fill="none" stroke="var(--rl-mov)" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"></path></svg>';
const CROSS = '<svg width="14" height="14" viewBox="0 0 14 14" role="img" aria-label="Failed"><path d="M3.75 3.75l6.5 6.5M10.25 3.75l-6.5 6.5" fill="none" stroke="var(--rl-del)" stroke-width="1.7" stroke-linecap="round"></path></svg>';

/** The reports of the current comparison, for the list and for the downloadable check report. */
let reports: CheckReport[] = [];
let reportContext: { originalName: string; modifiedName: string; when: Date } | undefined;

function showReport(kind: 'tracked' | 'static' | 'pdf' | 'changed' | 'pdfcompare' | 'annotated' | 'issues' | 'clean', report: CheckReport): void {
  const list = element<HTMLUListElement>(`report-${kind}`);
  list.replaceChildren();
  for (const check of report.checks) {
    const item = document.createElement('li');
    item.dataset.check = check.id;
    item.dataset.passed = String(check.passed);
    item.innerHTML = check.passed ? TICK : CROSS;
    const body = document.createElement('div');
    body.className = 'rl-checkbody';
    const title = document.createElement('span');
    title.textContent = check.title;
    body.append(title);
    if (check.failure) {
      const detail = document.createElement('div');
      detail.className = 'failure';
      const lines = [check.failure.message];
      if (check.failure.where) lines.push(`Where: ${check.failure.where}`);
      if (check.failure.expected !== undefined) lines.push(`Expected: ${check.failure.expected}`);
      if (check.failure.found !== undefined) lines.push(`Found: ${check.failure.found}`);
      detail.textContent = lines.join('\n');
      body.append(detail);
    }
    item.append(body);
    list.append(item);
  }
  const failed = report.checks.filter((check) => !check.passed).length;
  const verdict = element(`verdict-${kind}`);
  verdict.dataset.passed = String(report.passed && failed === 0);
  verdict.textContent = failed ? `${failed} failed` : 'all passed';
}

/** The PDF's entry in the list of checks when its own comparison was not a full match: a note, not a failure. */
let pdfNote: string | undefined;
function showPdfNote(): void {
  const list = element<HTMLUListElement>('report-pdf');
  list.replaceChildren();
  const item = document.createElement('li');
  item.dataset.check = 'pdf-note';
  const body = document.createElement('div');
  body.className = 'rl-checkbody';
  body.textContent = PDF_NOTE;
  item.append(body);
  list.append(item);
  const verdict = element('verdict-pdf');
  delete verdict.dataset.passed;
  verdict.textContent = 'text may be missing';
}

function renderChecksSummary(): void {
  const all = reports.flatMap((report) => report.checks);
  const passed = all.filter((check) => check.passed).length;
  const allPassed = passed === all.length && reports.every((report) => report.passed);
  element('checks-summary').textContent = `${passed} of ${all.length} checks passed`;
  checksToggle.dataset.passed = String(allPassed);
  setHidden('checks-ok', !allPassed);
  setHidden('checks-bad', allPassed);
}

function setChecksOpen(open: boolean): void {
  checksToggle.setAttribute('aria-expanded', String(open));
  setHidden('rl-checklist', !open);
}
checksToggle.addEventListener('click', () => {
  setChecksOpen(checksToggle.getAttribute('aria-expanded') !== 'true');
});

function refreshReportLink(): void {
  if (!reportContext) return;
  const link = element<HTMLAnchorElement>('download-report');
  if (link.href) URL.revokeObjectURL(link.href);
  const parts = reports.map((report) => reportAsText(report, reportContext!));
  if (pdfNote) parts.push(`Output: PDF of the static redline\n${pdfNote}\n`);
  link.href = URL.createObjectURL(new Blob([parts.join('\n')], { type: 'text/plain;charset=utf-8' }));
  link.hidden = false;
}

// ---------- the room, the three views, and the export sheet ----------

const everything = new Everything(
  {
    goTo,
    viewChanged: (view) => {
      if (view !== 'insights') remember('redline.view', view);
      else insights.shown();
      // The pages stay laid out behind the room: it is painted from them.
      viewer.classList.toggle('is-behind', view !== 'page');
      if (stage !== 'done') return;
      // The other views have no scrolling of their own: they show the change the reader had come to.
      if (view !== 'page' && toldNow !== stopNow) {
        toldNow = stopNow;
        renderCounter();
      }
      // Which pages are shown, and whether they are the original ones, is a choice of the Page view alone: the other
      // two views are made from the whole redline, so it is laid out in full for them.
      syncViewerModeUi();
      if (view === 'page' && (everything.touched || onOriginals()) && stopNow) goTo(stopNow);
    },
    step,
  },
  recall('redline.view', REDLINE_VIEWS, 'everything'),
);
const insights = new Insights({ jump: jumpTo, say: (message) => showViewerToast(message, { autoHideMs: 2500 }) });
wireTheme(() => everything.repaint());

const exportSheet = element('export-sheet');
function openExport(): void {
  setHidden('export-notice', true);
  void countIssues();
  document.body.setAttribute('data-export', '');
  exportSheet.inert = false;
  element('workspace').inert = true;
  element('export-close').focus({ preventScroll: true });
}
function closeExport(returnFocus: boolean): void {
  if (exportSheet.inert) return;
  document.body.removeAttribute('data-export');
  exportSheet.inert = true;
  element('workspace').inert = false;
  if (returnFocus) element('export-open').focus();
}
element('export-open').addEventListener('click', openExport);
element('export-close').addEventListener('click', () => closeExport(true));
element('export-veil').addEventListener('click', () => closeExport(true));
for (const id of ['withheld-checks', 'withheld-notice-open']) {
  element(id).addEventListener('click', () => {
    openExport();
    setChecksOpen(true);
    checksToggle.scrollIntoView({ block: 'center' });
  });
}
element('export-notice-open').addEventListener('click', openExport);
element('export-notice-dismiss').addEventListener('click', () => setHidden('export-notice', true));
downloadButton.addEventListener('click', async () => {
  const asked = released;
  await download();
  // The answer stands in the Export panel. If that was closed while the file was being made, it is said over the document.
  const { state } = pdfStatus.dataset;
  if (!exportSheet.inert || released !== asked || !(state === 'error' || state === 'note' || state === 'told')) return;
  element('export-notice-text').textContent = pdfStatus.textContent;
  setHidden('export-notice', false);
});
document.addEventListener('keydown', (event) => {
  if (event.key !== 'Escape') return;
  closeExport(true);
  document.body.removeAttribute('data-drawer');
});
element('drawer-open').addEventListener('click', () => document.body.setAttribute('data-drawer', ''));
element('drawer-veil').addEventListener('click', () => document.body.removeAttribute('data-drawer'));

// ---------- the viewer: layout, page colour, change navigation ----------

/** The reader is looking at the original PDF pages: chosen in the Page view, and only there. */
const onOriginals = (): boolean => !!released && released.pairKind !== 'docx-docx' && viewMode === 'original' && everything.view === 'page';

// On a phone the page's tools stand above it, in as many rows as they need.
new ResizeObserver(([tools]) => {
  const height = tools!.borderBoxSize[0]!.blockSize;
  if (height) document.documentElement.style.setProperty('--rl-tools-height', `${height}px`);
}).observe(element('viewer-tools'));

let stopNow = 0;
/** The change the reader went to: the panel tells this one. Scrolling moves `stopNow` along, and leaves this alone. */
let toldNow = 0;
let ringed = false;
let positions: number[] | undefined;
/** True while the viewer is scrolling because an arrow was pressed, not because the reader scrolled. */
let steering = false;
let steeringTimer = 0;
/** Where that scrolling is headed. */
let steeringTo = 0;

const pageScrolls = (): boolean => viewer.scrollHeight <= viewer.clientHeight + 1;
const stopElements = (n: number): HTMLElement[] => Array.from(contentOf(doc).querySelectorAll<HTMLElement>(`[data-chg="${n}"]`)).filter((part) => !part.closest('[hidden]'));

function activeStopsTotal(): number {
  if (released && released.pairKind !== 'docx-docx') {
    if (onOriginals()) return originalView?.getStopsCount() ?? 0;
    if (model?.stops) return model.stops;
    return originalView?.getStopsCount() ?? 0;
  }
  return model?.stops ?? 0;
}

/** Where the reader is among the changes, and what the panel tells. */
function renderCounter(): void {
  renderPlace();
  // The list and the panel tell the redline's own numbered changes.
  everything.setCurrent(onOriginals() ? origTells : model?.stops ? toldNow : 0);
}

/** The count alone, as the reader scrolls. */
function renderPlace(): void {
  const total = activeStopsTotal();
  let current = 0;
  if (total > 0) {
    if (onOriginals()) {
      current = Math.min(origStopNow, total);
    } else if (model?.stops) {
      current = stopNow;
    } else {
      current = 0;
    }
  }
  counter.textContent = `${current} / ${total}`;
  element<HTMLButtonElement>('prev-change').disabled = !total;
  element<HTMLButtonElement>('next-change').disabled = !total;
}

function renderRing(): void {
  for (const old of Array.from(contentOf(doc).querySelectorAll('.rl-cur'))) old.classList.remove('rl-cur');
  if (ringed) for (const part of stopElements(stopNow)) part.classList.add('rl-cur');
}

/** Go to stop `n` on the original pages. The list follows to the change it shows. */
function setOrigStop(n: number, tells = links.toFlowing.get(n) ?? 0): void {
  origStopNow = n;
  origTells = tells;
  if (tells) stopNow = toldNow = tells;
}

/** Go to a place in the redline that Insights speaks of: a change, or a clause that did not change. */
let placeShown = 0;
function jumpTo(part: HTMLElement, stop: number | undefined): void {
  hideViewerToast();
  // It is a place in the text of the redline, not on the original pages.
  viewMode = 'flowing';
  if (stop && stopElements(stop).length) {
    everything.choose(stop);
  } else {
    everything.show('page');
    if (part.closest('.page-box')?.hasAttribute('hidden')) {
      pagesShown = 'all';
      syncViewerModeUi();
    }
    // The scrolling is the page's own, not a change being looked for: the counter follows it as it follows the reader.
    steering = false;
    if (pageScrolls()) window.scrollTo({ top: part.getBoundingClientRect().top + window.scrollY - window.innerHeight / 3 });
    else viewer.scrollTo({ top: part.getBoundingClientRect().top - viewer.getBoundingClientRect().top + viewer.scrollTop - viewer.clientHeight / 3 });
    // One place is shown at a time.
    ringed = false;
    renderRing();
    for (const old of Array.from(contentOf(doc).querySelectorAll('.rl-here'))) old.classList.remove('rl-here');
    part.classList.add('rl-here');
    window.clearTimeout(placeShown);
    placeShown = window.setTimeout(() => part.classList.remove('rl-here'), 2500);
  }
  viewer.focus({ preventScroll: true });
}

/** Make change `n` the current one, and bring it into view. Going from change to change happens all day: it jumps, it does not glide. */
function goTo(n: number): void {
  if (onOriginals() && originalView) {
    const there = links.toOriginal.get(n);
    const hint = flowingStopHints.find((one) => one.stop === n);
    if (there) {
      setOrigStop(there, n);
      originalView.focusStop(there, true);
    } else if (hint) {
      // Which mark it is cannot be told for certain, but its page can.
      originalView.focusPage(hint);
      setOrigStop(origStopNow, n);
    }
    renderCounter();
    return;
  }
  stopNow = toldNow = n;
  ringed = true;
  renderCounter();
  renderRing();
  const first = stopElements(stopNow)[0];
  if (!first || everything.view !== 'page') return;
  // It is already in plain view: the page stays still, and only the ring moves.
  const seen = first.getBoundingClientRect();
  const view = pageScrolls() ? { top: 0, height: window.innerHeight } : { top: viewer.getBoundingClientRect().top, height: viewer.clientHeight };
  // On a phone the panel stands over the foot of the page, and may still be on its way in.
  const panel = element('detail');
  const room = panel.parentElement!;
  const foot = panel.offsetWidth >= room.clientWidth ? room.getBoundingClientRect().bottom - panel.offsetHeight : Infinity;
  const uncovered = (y: number): boolean => document.elementFromPoint(seen.left + seen.width / 2, y) === doc;
  if (seen.height && seen.top > view.top + view.height * 0.12 && seen.bottom < Math.min(view.top + view.height * 0.75, foot - 12) && uncovered(seen.top + 1) && uncovered(seen.bottom - 1)) {
    steeringTo = pageScrolls() ? window.scrollY : viewer.scrollTop;
    steering = false;
    return;
  }
  steering = true;
  window.clearTimeout(steeringTimer);
  steeringTimer = window.setTimeout(() => (steering = false), 2000);
  const from = pageScrolls() ? window.scrollY : viewer.scrollTop;
  if (pageScrolls()) {
    const top = first.getBoundingClientRect().top + window.scrollY - window.innerHeight / 3;
    steeringTo = Math.max(0, Math.min(top, document.documentElement.scrollHeight - window.innerHeight));
    window.scrollTo({ top: steeringTo });
  } else {
    const top = first.getBoundingClientRect().top - viewer.getBoundingClientRect().top + viewer.scrollTop - viewer.clientHeight / 3;
    steeringTo = Math.max(0, Math.min(top, viewer.scrollHeight - viewer.clientHeight));
    viewer.scrollTo({ top: steeringTo });
  }
  // Already there: nothing will scroll, so nothing will say that it has stopped.
  if (Math.abs(from - steeringTo) < 1) steering = false;
}

function step(by: number): void {
  if (released && released.pairKind !== 'docx-docx' && (onOriginals() || !model?.stops)) {
    const visualTotal = originalView?.getStopsCount() ?? 0;
    if (!visualTotal || !originalView) return;
    if (viewMode !== 'original') {
      viewMode = 'original';
      setOrigStop(0);
      syncViewerModeUi();
    }
    if (everything.view !== 'page') everything.show('page');
    setOrigStop(
      origStopNow <= 0
        ? by > 0
          ? 1
          : visualTotal
        : ((origStopNow - 1 + by + visualTotal) % visualTotal) + 1,
    );
    originalView.focusStop(origStopNow, true);
    renderCounter();
    return;
  }

  if (!model?.stops) return;
  // The change in the counter may be one the reader has not come to yet, or has scrolled past: then it is the next one itself.
  if (everything.view === 'page' && !everything.tells(stopNow)) {
    const at = stopElements(stopNow)[0]?.getBoundingClientRect();
    const top = pageScrolls() ? 0 : viewer.getBoundingClientRect().top;
    const bottom = pageScrolls() ? window.innerHeight : top + viewer.clientHeight;
    if (at?.height && (by > 0 ? at.top > bottom : at.bottom < top)) return everything.choose(stopNow);
  }
  everything.step(by, stopNow);
}
element('prev-change').addEventListener('click', () => step(-1));
element('next-change').addEventListener('click', () => step(1));

let pageSpans: Array<{ page: number; top: number; bottom: number }> | undefined;
/** The page the reader is on. The cover page has no changes of its own: there the panel holds the first page that has. It stays the same while any of it is in the middle half of the view, so that a small scroll never turns the panel. */
function pageInFront(origin: number, line: number): number {
  pageSpans ??= pageBoxesOf(doc)
    .filter((box) => box.offsetHeight > 0)
    .map((box) => {
      const { top, bottom } = box.getBoundingClientRect();
      return { page: Number(box.dataset.page), top: top - origin, bottom: bottom - origin };
    });
  const tall = pageScrolls() ? window.innerHeight : viewer.clientHeight;
  const from = line - tall / 3;
  const now = pageSpans.find((span) => span.page === everything.page);
  if (now && now.bottom > from + tall / 4 && now.top < from + (tall * 3) / 4) return now.page;
  const middle = from + tall / 2;
  const front = (pageSpans.find((span) => span.bottom >= middle) ?? pageSpans[pageSpans.length - 1])?.page ?? 0;
  return front === 1 ? everything.firstPage || 1 : front;
}

/** The reader scrolled by hand: the counter follows to the change nearest the top third of the view. No ring until an arrow is pressed. */
let scrollQueued = false;
function onScroll(): void {
  if (steering || scrollQueued || !model?.stops || viewer.hidden || everything.view !== 'page' || onOriginals()) return;
  scrollQueued = true;
  requestAnimationFrame(() => {
    scrollQueued = false;
    if (steering || !model?.stops || everything.view !== 'page' || onOriginals()) return;
    const total = model.stops;
    const whole = pageScrolls();
    // A late scroll event at the arrow destination is not a manual move.
    // Several changes can share a line, so remeasuring would select the first.
    if (ringed && Math.abs((whole ? window.scrollY : viewer.scrollTop) - steeringTo) < 1) return;
    const origin = whole ? -window.scrollY : viewer.getBoundingClientRect().top - viewer.scrollTop;
    positions ??= measureStopPositions(contentOf(doc).querySelectorAll<HTMLElement>('[data-chg]'), total, origin);
    const line = whole ? window.scrollY + window.innerHeight / 3 : viewer.scrollTop + viewer.clientHeight / 3;
    everything.setPlace(pageInFront(origin, line));
    // While the change that was gone to is still in view, the reader is still at it.
    const told = stopElements(toldNow)[0]?.getBoundingClientRect();
    if (stopNow === toldNow && told?.height && told.bottom > origin + line - (whole ? window.innerHeight : viewer.clientHeight) / 3 && told.top < origin + line + ((whole ? window.innerHeight : viewer.clientHeight) * 2) / 3) return;
    let nearest = 0;
    for (let i = 1; i < total; i++) if (Math.abs(positions[i]! - line) < Math.abs(positions[nearest]! - line)) nearest = i;
    if (nearest + 1 === stopNow && !ringed) return;
    if (nearest + 1 !== stopNow) {
      stopNow = nearest + 1;
      ringed = false;
      renderPlace();
      renderRing();
    }
  });
}
viewer.addEventListener('scroll', onScroll, { passive: true });
window.addEventListener('scroll', onScroll, { passive: true });
// The arrow's scrolling is over when it has arrived. (A scroll that was already under way when the arrow was pressed
// also ends, and says so; that is not the arrow's.)
for (const target of [viewer, window]) {
  target.addEventListener('scrollend', () => {
    if (Math.abs((pageScrolls() ? window.scrollY : viewer.scrollTop) - steeringTo) < 2) steering = false;
  });
}
new ResizeObserver(() => (positions = pageSpans = undefined)).observe(doc);
// A change pressed on the page itself opens in the panel. The page stays where it is.
doc.addEventListener('click', (event) => {
  const mark = (event.composedPath()[0] as Element | undefined)?.closest?.<HTMLElement>('[data-chg]');
  const n = Number(mark?.dataset.chg);
  if (!n || everything.view !== 'page' || window.getSelection()?.toString()) return;
  everything.choose(n);
});

/** Dark or light paper styling only; avoids rebuilding page-gap elements when toggled. */
function applyPaper(): void {
  element('page-dark').setAttribute('aria-pressed', String(paper === 'dark'));
  element('page-light').setAttribute('aria-pressed', String(paper === 'light'));
  doc.classList.toggle('rl-dark', paper === 'dark');
}

/** Which pages are shown, and on what paper. */
function applyView(): void {
  if (onOriginals() && originalView) {
    const summary = originalView.getPagesSummary();
    const some = summary.changed > 0;
    if (!some) pagesShown = 'all';
    element('pages-all').setAttribute('aria-pressed', String(pagesShown === 'all'));
    element('pages-changed').setAttribute('aria-pressed', String(pagesShown === 'changed'));
    element<HTMLButtonElement>('pages-changed').disabled = !some;
    element('pages-changed-label').textContent = some ? `changed pages · ${summary.changed} of ${summary.total}` : 'changed pages';
    originalView.setPagesShown(pagesShown);
    return;
  }

  const some = !!pages?.changed.length;
  if (!some) pagesShown = 'all';
  element('pages-all').setAttribute('aria-pressed', String(pagesShown === 'all'));
  element('pages-changed').setAttribute('aria-pressed', String(pagesShown === 'changed'));
  element<HTMLButtonElement>('pages-changed').disabled = !some;
  // The cover page comes with the changed pages; it is not counted as one of them.
  element('pages-changed-label').textContent = pages && some ? `changed pages · ${pages.changed.length} of ${pages.pages}` : 'changed pages';
  applyPaper();
  if (!pages) return;
  showPages(doc, pages, everything.view === 'page' ? pagesShown : 'all');
  positions = pageSpans = undefined;
  renderRing();
}

function syncViewerModeUi(): void {
  const showOriginal = hasOriginalPages();
  const isPdfPdf = released?.pairKind === 'pdf-pdf';
  if (!showOriginal) {
    viewMode = 'flowing';
    setHidden('view-mode-switch', true);
    setHidden('orig-layout-switch', true);
    setHidden('ocr-visual-banner', true);
    setHidden('pdf-original-host', true);
    doc.hidden = false;
    setHidden('paper-switch', false);
    applyView();
    applyZoom();
    renderCounter();
    return;
  }

  setHidden('view-mode-switch', false);
  setHidden('orig-layout-switch', !(isPdfPdf && viewMode === 'original'));
  element('orig-layout-single').setAttribute('aria-pressed', String(origLayout === 'single'));
  element('orig-layout-dual').setAttribute('aria-pressed', String(origLayout === 'dual'));

  element('view-flowing').setAttribute('aria-pressed', String(viewMode === 'flowing'));
  element('view-original').setAttribute('aria-pressed', String(viewMode === 'original'));

  const bannerText = released?.bannerText;
  const showBanner = !onOriginals() && !!bannerText && !bannerDismissed;
  if (bannerText) {
    element('ocr-visual-banner-text').textContent = bannerText;
  }
  setHidden('ocr-visual-banner', !showBanner);

  doc.hidden = onOriginals();
  setHidden('pdf-original-host', !onOriginals());
  setHidden('paper-switch', viewMode !== 'flowing');
  applyView();
  applyZoom();
  if (onOriginals()) {
    originalView?.refresh();
  }
  renderCounter();
}

for (const [id, value] of [['pages-all', 'all'], ['pages-changed', 'changed']] as const) {
  element(id).addEventListener('click', () => {
    if ((pagesFilterPending ?? pagesShown) === value) return;
    pagesFilterSeq += 1;
    const seq = pagesFilterSeq;
    const expectedReleased = released;
    const expectedMode = viewMode;
    pagesFilterPending = value;
    element('pages-all').setAttribute('aria-pressed', String(value === 'all'));
    element('pages-changed').setAttribute('aria-pressed', String(value === 'changed'));
    const startedAt = performance.now();
    showViewerBusy(
      value === 'changed' ? 'Preparing changed pages…' : 'Showing all pages…',
      value === 'changed'
        ? 'Hiding unchanged pages from the redline view.'
        : 'Restoring every page of the redline.',
    );
    void (async () => {
      try {
        await nextTwoFrames();
        if (seq !== pagesFilterSeq || released !== expectedReleased || viewMode !== expectedMode) return;
        if (released && released.pairKind !== 'docx-docx' && viewMode === 'original') {
          pagesShown = value;
          applyView();
          if (originalView) {
            await originalView.waitForVisibleRenders();
            if (seq !== pagesFilterSeq || released !== expectedReleased || viewMode !== expectedMode) return;
            originalView.refresh();
          }
          const elapsed = performance.now() - startedAt;
          if (elapsed < 180) {
            await new Promise((resolve) => window.setTimeout(resolve, Math.ceil(180 - elapsed)));
            if (seq !== pagesFilterSeq || released !== expectedReleased || viewMode !== expectedMode) return;
          }
          if (originalView) {
            const summary = originalView.getPagesSummary();
            showViewerToast(
              value === 'changed'
                ? `Showing ${summary.changed} of ${summary.total} changed pages`
                : `Showing all ${summary.total} pages`,
              { autoHideMs: 2400 },
            );
          } else {
            hideViewerToast();
          }
          return;
        }

        // The change the reader is at stays where it is on the screen, as far as the pages allow.
        const anchor = stopElements(stopNow)[0];
        const before = anchor?.getBoundingClientRect().top;
        pagesShown = value;
        applyView();
        const after = anchor?.getBoundingClientRect().top;
        if (before !== undefined && after !== undefined && anchor?.isConnected) {
          if (pageScrolls()) window.scrollBy(0, after - before);
          else viewer.scrollTop += after - before;
        } else viewer.scrollTop = 0;

        const elapsed = performance.now() - startedAt;
        if (elapsed < 180) {
          await new Promise((resolve) => window.setTimeout(resolve, Math.ceil(180 - elapsed)));
          if (seq !== pagesFilterSeq || released !== expectedReleased || viewMode !== expectedMode) return;
        }
        if (pages) {
          showViewerToast(
            value === 'changed'
              ? `Showing ${pages.changed.length} of ${pages.pages} changed pages`
              : `Showing all ${pages.pages} pages`,
            { autoHideMs: 2400 },
          );
        } else {
          hideViewerToast();
        }
      } finally {
        if (seq === pagesFilterSeq) {
          pagesFilterPending = undefined;
          hideViewerBusy();
        }
      }
    })();
  });
}
for (const [id, value] of [['page-dark', 'dark'], ['page-light', 'light']] as const) {
  element(id).addEventListener('click', () => {
    paper = value;
    remember('redline.paper', value);
    applyPaper();
  });
}

for (const [id, layout] of [
  ['orig-layout-single', 'single'],
  ['orig-layout-dual', 'dual'],
] as const) {
  element(id).addEventListener('click', () => {
    if (!released || released.pairKind !== 'pdf-pdf' || origLayout === layout) return;
    origLayout = layout;
    originalView?.setLayout(layout);
    syncViewerModeUi();
  });
}

element('zoom-out').addEventListener('click', () => stepZoom(-1));
element('zoom-in').addEventListener('click', () => stepZoom(1));
element('zoom-reset').addEventListener('click', () => {
  if (userZoom === 1) return;
  userZoom = 1;
  applyZoom();
});
document.addEventListener('keydown', (ev) => {
  if (element('viewer-tools').hidden || everything.view !== 'page' || !(ev.ctrlKey || ev.metaKey)) return;
  const activeTag = (document.activeElement as HTMLElement | null)?.tagName;
  if (activeTag === 'INPUT' || activeTag === 'TEXTAREA') return;
  if (ev.key === '+' || ev.key === '=') {
    ev.preventDefault();
    stepZoom(1);
  } else if (ev.key === '-') {
    ev.preventDefault();
    stepZoom(-1);
  } else if (ev.key === '0') {
    ev.preventDefault();
    userZoom = 1;
    applyZoom();
  }
});

function switchToOriginalView(): void {
  if (!hasOriginalPages()) return;
  pagesFilterSeq += 1;
  if (pagesFilterPending !== undefined) {
    pagesFilterPending = undefined;
  }
  hideViewerBusy();
  hideViewerToast();
  viewMode = 'original';
  if (everything.view === 'page') syncViewerModeUi();
  else everything.show('page');
  if (stopNow) {
    goTo(stopNow);
  } else if (originalView && !model?.stops && originalView.getStopsCount() > 0) {
    setOrigStop(1);
    originalView.focusStop(1, true);
    renderCounter();
  } else {
    viewer.scrollTop = 0;
  }
}

element('view-flowing').addEventListener('click', () => {
  if (!released || released.pairKind === 'docx-docx' || viewMode === 'flowing') return;
  pagesFilterSeq += 1;
  if (pagesFilterPending !== undefined) {
    pagesFilterPending = undefined;
  }
  hideViewerBusy();
  hideViewerToast();
  viewMode = 'flowing';
  syncViewerModeUi();
  if (everything.touched && stopNow) goTo(stopNow);
  else viewer.scrollTop = 0;
});
element('view-original').addEventListener('click', () => {
  if (viewMode === 'original' || !hasOriginalPages()) return;
  switchToOriginalView();
});
element('banner-view-original').addEventListener('click', () => {
  switchToOriginalView();
});
element('banner-dismiss').addEventListener('click', () => {
  bannerDismissed = true;
  setHidden('ocr-visual-banner', true);
});

// Pages are shown at their real size, scaled by user zoom and shrunk where the viewer is narrower than a page.
element('viewer-warning-dismiss').addEventListener('click', () => {
  setHidden('viewer-warning', true);
});
new ResizeObserver(() => applyZoom()).observe(viewer);

// ---------- showing a finished comparison ----------

async function show(result: FlowResult, names: { originalName: string; modifiedName: string }, when: Date): Promise<void> {
  released = { pairKind: 'docx-docx', tracked: result.tracked.file, staticRedline: result.staticRedline.file, pdfFailed: false, hasChanges: !!result.counts && Object.values(result.counts).some((count) => count > 0) };
  showReport('tracked', result.tracked.report);
  showReport('static', result.staticRedline.report);
  reports = [result.staticRedline.report, result.tracked.report];
  reportContext = { ...names, when };
  refreshReportLink();
  renderChecksSummary();

  // The counts are shown only with a static redline the Checker passed (it has then confirmed them).
  if (result.counts) {
    let total = 0;
    for (const [key, value] of Object.entries(result.counts)) {
      total += value;
      const cell = document.querySelector(`#summary [data-count="${key}"]`);
      if (cell) cell.textContent = String(value);
    }
    element('changes-total').textContent = String(total);
  }

  // The viewer shows the static redline, and only if the Checker passed it.
  // Try native Rust HTML first, check the laid-out pages against the Word file,
  // lazily fall back to docxodus if Rust fails or disagrees, and warn (never block downloads) if both disagree.
  model = undefined;
  pages = undefined;
  setHidden('viewer-warning', true);
  if (result.staticRedline.file) {
    const file = result.staticRedline.file;
    const drawHtml = async (html: string): Promise<{ model: RedlineModel; pages: PagesView }> => {
      const renderedModel = buildRedline(html);
      await new Promise((resolve) => requestAnimationFrame(resolve));
      viewer.hidden = false;
      viewer.classList.add('is-measuring');
      try {
        const laidOut = await layOut(doc, renderedModel);
        return { model: renderedModel, pages: laidOut };
      } finally {
        viewer.classList.remove('is-measuring');
        viewer.hidden = true;
      }
    };
    const safeCheckViewer = async (): Promise<{ passed: boolean; crashed: boolean }> => {
      try {
        let pagesSnap: ReturnType<typeof extractViewerSnapshot>;
        viewer.hidden = false;
        viewer.classList.add('is-measuring');
        try {
          pagesSnap = extractViewerSnapshot(contentOf(doc));
        } finally {
          viewer.classList.remove('is-measuring');
          viewer.hidden = true;
        }
        const report = await checker.checkViewerPages({ staticRedline: file, pages: pagesSnap });
        return { passed: report.passed, crashed: false };
      } catch {
        return { passed: false, crashed: true };
      }
    };

    let rustHtml: string | undefined;
    let rustDrawn: { model: RedlineModel; pages: PagesView } | undefined;
    let check: { passed: boolean; crashed: boolean } = { passed: false, crashed: false };
    let usedEngine: 'rust' | 'docxodus' = 'rust';
    let attempt: { model: RedlineModel; pages: PagesView } | undefined;

    try {
      rustHtml = await producer.renderHtml(file, 'rust');
      rustDrawn = await drawHtml(rustHtml);
      attempt = rustDrawn;
      check = await safeCheckViewer();
    } catch {
      rustDrawn = undefined;
      attempt = undefined;
    }

    const shouldTryFallback = !attempt || (!check.passed && !check.crashed);
    if (shouldTryFallback) {
      let touchedDom = false;
      try {
        const fallbackHtml = await producer.renderHtml(file, 'docxodus');
        touchedDom = true;
        const fallbackDrawn = await drawHtml(fallbackHtml);
        attempt = fallbackDrawn;
        usedEngine = 'docxodus';
        check = await safeCheckViewer();
      } catch {
        if (rustHtml && rustDrawn) {
          usedEngine = 'rust';
          if (touchedDom) {
            try {
              attempt = await drawHtml(rustHtml);
            } catch {
              attempt = rustDrawn;
            }
          } else {
            attempt = rustDrawn;
          }
          if (!check.crashed) check = { passed: false, crashed: false };
        }
      }
    }

    if (attempt) {
      model = attempt.model;
      pages = attempt.pages;
      status.dataset.viewerEngine = usedEngine;
      status.dataset.viewerChecked = check.passed ? 'passed' : 'warn';
      if (!check.passed) {
        element('viewer-warning-text').textContent = 'Some words or clause numbers on screen may differ from the Word file. The downloaded Word files passed every check.';
        setHidden('viewer-warning', false);
      }
    } else {
      model = undefined;
      pages = undefined;
      clear(doc);
      element('withheld-title').textContent = 'redline not shown';
      viewerMessage.textContent = 'The redline passed its checks but could not be displayed here. You can still download it.';
    }
  } else {
    element('withheld-title').textContent = 'redline withheld';
    viewerMessage.textContent = `The ${OUTPUT_NAME['static-redline'].toLowerCase()} did not pass its checks, so it is not shown. The checks say which one failed and where.`;
  }
  stopNow = toldNow = model?.stops ? 1 : 0;
  ringed = !!model?.stops;
  viewer.setAttribute('aria-label', `Redline of ${chosen.modified ? baseName(chosen.modified.file) : 'the document'}`);
}

let nextComparisonId = 1;
let activeAbort: AbortController | undefined;
let cancelledByUser = false;

function resetLoadingUi(): void {
  element('loading-title').textContent = 'creating redline';
  element('loading-subtitle').textContent = 'Comparing two documents in your browser';
  element('create-countdown').textContent = '';
  element('loading-ocr-text').textContent = '';
  element('loading-ocr-advisory').textContent = '';
  element('loading-progress-label').textContent = '';
  setHidden('loading-ocr-notice', true);
  setHidden('loading-ocr-advisory', true);
  setHidden('loading-progress-wrap', true);
  setHidden('create-cancel', true);
  const bar = element('loading-progressbar');
  bar.setAttribute('aria-valuenow', '0');
  element('loading-progressbar-fill').style.width = '0%';
}

function setLoadingProgress(percent: number, label: string): void {
  const clamped = Math.max(0, Math.min(100, Math.round(percent)));
  setHidden('loading-progress-wrap', false);
  element('loading-progress-label').textContent = label;
  element('loading-progressbar').setAttribute('aria-valuenow', String(clamped));
  element('loading-progressbar-fill').style.width = `${clamped}%`;
}

async function showPhase1Result(
  result: PdfFlowResult,
  pairKind: Exclude<PairKind, 'docx-docx'>,
  originalBytes: Uint8Array,
  modifiedBytes: Uint8Array,
  details: { originalName: string; modifiedName: string; comparedAt: string; trackedChangesIn?: 'original' | 'modified' },
  when: Date,
): Promise<void> {
  reportContext = { originalName: details.originalName, modifiedName: details.modifiedName, when };
  reports = [result.report];
  showReport('pdfcompare', result.report);
  setHidden('group-static', true);
  setHidden('group-tracked', true);
  setHidden('group-pdfcompare', false);
  refreshReportLink();
  renderChecksSummary();

  if (!result.released) {
    released = undefined;
    model = undefined;
    clear(doc);
    originalView?.destroy();
    originalView = undefined;
    element('withheld-title').textContent = 'redline withheld';
    viewerMessage.textContent =
      result.report.checks.find((c) => !c.passed)?.failure?.message ??
      'The comparison did not pass its independent checks, so it is not shown. See the checks.';
    return;
  }

  const rel = result.released;
  const counts = rel.diff.counts;
  const totalChanges = counts.insertions + counts.deletions + counts.moves;
  const ocrPageCount = rel.ocrAudit.original.length + rel.ocrAudit.modified.length;
  const targetPdfBytes = rel.targetSide === 'modified' ? modifiedBytes : originalBytes;

  released = {
    pairKind,
    staticRedline: rel.staticDocx,
    pdf: rel.flowingPdf,
    pdfFailed: false,
    hasChanges: totalChanges > 0,
    diff: rel.diff,
    visualBoxes: [],
    ocrPageCount,
    targetSide: rel.targetSide,
    targetPdfBytes,
    details,
    bannerText: resolvePhase1Banner({ textChanges: totalChanges, visualCount: 0, ocrPageCount }),
  };

  const insertCell = document.querySelector('#summary [data-count="insertions"]');
  const deleteCell = document.querySelector('#summary [data-count="deletions"]');
  const moveCell = document.querySelector('#summary [data-count="moves"]');
  if (insertCell) insertCell.textContent = String(counts.insertions);
  if (deleteCell) deleteCell.textContent = String(counts.deletions);
  if (moveCell) moveCell.textContent = String(counts.moves);
  element('changes-total').textContent = String(totalChanges);
  setHidden('card-formatting', true);

  viewMode = 'flowing';
  origLayout = 'single';
  userZoom = 1;
  pagesShown = 'all';
  bannerDismissed = false;
  origStopNow = 0;
  origTells = 0;
  links = linkStops([], []);

  try {
    const [{ renderFlowingRedlineView }, originalModule] = await Promise.all([
      import('./app/pdf-flowing-view'),
      ocrPageCount > 0 ? import('./app/pdf-original-view') : Promise.resolve(undefined),
    ]);
    await new Promise((resolve) => requestAnimationFrame(resolve));
    viewer.hidden = false;
    viewer.classList.add('is-measuring');
    try {
      const flowing = await renderFlowingRedlineView(
        doc,
        rel.diff,
        {
          originalName: details.originalName,
          modifiedName: details.modifiedName,
          comparedAt: details.comparedAt,
          trackedChangesIn: details.trackedChangesIn,
        },
        ocrPageCount > 0
          ? {
              onInspectOriginalPage: (hint) => {
                if (!hasOriginalPages()) return;
                viewMode = 'original';
                syncViewerModeUi();
                goTo(hint.stop);
              },
            }
          : {},
      );
      pages = flowing.pages;
      flowingStopHints = flowing.stopHints;
      model = {
        css: '',
        body: doc,
        stops: flowing.stops,
        fonts: [],
        characters: 0,
      };
    } finally {
      viewer.classList.remove('is-measuring');
      viewer.hidden = true;
    }

    originalView?.destroy();
    if (ocrPageCount > 0 && originalModule) {
      originalView = new originalModule.OriginalPagesView({
        host: element('pdf-original-host'),
        scrollContainer: viewer,
        pairKind,
        targetSide: rel.targetSide,
        originalPdf: pairKind === 'pdf-pdf' || rel.targetSide === 'original' ? originalBytes : undefined,
        modifiedPdf: pairKind === 'pdf-pdf' || rel.targetSide === 'modified' ? modifiedBytes : undefined,
        diff: rel.diff,
        pagesShown: 'all',
        layout: origLayout,
        zoom: userZoom,
        onActiveStopChange: (stopNum) => {
          setOrigStop(stopNum);
          renderCounter();
        },
      });
      links = linkStops(flowingStopHints, originalView.getStops());
    } else {
      originalView = undefined;
    }
  } catch {
    model = undefined;
    pages = undefined;
    flowingStopHints = [];
    clear(doc);
    originalView?.destroy();
    originalView = undefined;
    element('withheld-title').textContent = 'redline not shown';
    viewerMessage.textContent = 'The redline passed its checks but could not be displayed here. You can still download it.';
  }

  stopNow = toldNow = model?.stops ? 1 : 0;
  ringed = !!model?.stops;
  viewer.setAttribute('aria-label', `Redline of ${chosen.modified ? baseName(chosen.modified.file) : 'the document'}`);
}

async function createPhase1(
  original: ChosenFile,
  modified: ChosenFile,
  pairKind: Exclude<PairKind, 'docx-docx'>,
): Promise<void> {
  running = true;
  clearResults();
  resetLoadingUi();
  setStage('loading');
  setHidden('create-cancel', false);
  say('working', '');

  const controller = new AbortController();
  activeAbort = controller;
  cancelledByUser = false;

  const started = performance.now();
  let outcome: (() => void) | undefined;
  /** The comparison ran to its end and the Checker spoke, whether or not it let the redline through. */
  let judged = false;
  let origAnalysisRef: PdfAnalysis | undefined;
  let modAnalysisRef: PdfAnalysis | undefined;
  let totalOcrNeeded = 0;
  let doneOcrPages = 0;
  let ocrStartMs = 0;

  try {
    const when = new Date();
    const names = {
      originalName: displayName(original.file.name),
      modifiedName: displayName(modified.file.name),
    };
    const trackedChangesIn: 'original' | 'modified' | undefined =
      original.kind === 'docx' && original.hasTrackedChanges
        ? 'original'
        : modified.kind === 'docx' && modified.hasTrackedChanges
          ? 'modified'
          : undefined;
    const details = { ...names, comparedAt: formatComparedAt(when), trackedChangesIn };
    const [
      { buildStaticRedlineDocx, buildFlowingRedlinePdf },
      { renderPdfPagesToRgba },
    ] = await Promise.all([
      import('./producer/local-exporters'),
      import('./app/pdf-raster'),
    ]);

    const result = await runPdfComparison(
      {
        original: original.bytes,
        modified: modified.bytes,
        originalKind: original.kind,
        modifiedKind: modified.kind,
        details,
      },
      {
        analyzePdf: async (pdfBytes) => {
          const analysis = await getPdfCompareClient().analyzePdf(pdfBytes);
          if (!origAnalysisRef && original.kind === 'pdf' && pdfBytes === original.bytes) {
            origAnalysisRef = analysis;
          } else if (modified.kind === 'pdf' && pdfBytes === modified.bytes) {
            modAnalysisRef = analysis;
          }
          return analysis;
        },
        extractDocxIr: (docxBytes) => getPdfCompareClient().extractDocxIr(docxBytes),
        compareIr: (cmpInput) => getPdfCompareClient().compareIr(cmpInput),
        rasterizePages: (pdfBytes, pageNumbers, signal) =>
          renderPdfPagesToRgba(pdfBytes, pageNumbers, { signal }),
        ocrPages: async (frames, signal) => {
          if (ocrStartMs === 0) ocrStartMs = performance.now();
          const res = await getPdfOcrClient().ocrPages(
            frames,
            {
              onDownloadProgress: ({ loadedBytes }) => {
                const loadedMb = (loadedBytes / (1024 * 1024)).toFixed(1);
                const pct = Math.min(100, (loadedBytes / (29.7 * 1024 * 1024)) * 100);
                const label =
                  pct >= 100
                    ? `Starting offline OCR (page 1 of ${Math.max(1, totalOcrNeeded)})…`
                    : `Downloading offline OCR files once (${loadedMb} / 29.7 MB) — saved in your browser for future visits`;
                setLoadingProgress(pct, label);
              },
              onPageDone: () => {
                doneOcrPages += 1;
                const total = Math.max(1, totalOcrNeeded);
                const pct = Math.min(100, (doneOcrPages / total) * 100);
                setLoadingProgress(pct, `Scanning page ${doneOcrPages} of ${total}`);
                const left = estimateOcrRemainingSeconds(
                  doneOcrPages,
                  total,
                  Math.max(1, performance.now() - ocrStartMs),
                );
                const countdown = element('create-countdown');
                if (left > 0) {
                  createCountdown = `${left}s`;
                  countdown.textContent = `about ${left} second${left === 1 ? '' : 's'} left`;
                } else {
                  createCountdown = 'almost done';
                  countdown.textContent = 'almost done';
                }
                element('create-label').textContent = `creating redline · ${createCountdown}`;
              },
            },
            signal,
          );
          return { pages: res.pages };
        },
        onOcrNeeded: ({ origPages, modPages }) => {
          totalOcrNeeded = origPages.length + modPages.length;
          const totalDocPages = Math.max(
            totalOcrNeeded,
            (origAnalysisRef?.doc.page_count ?? original.pageCount ?? 0) +
              (modAnalysisRef?.doc.page_count ?? modified.pageCount ?? 0),
          );
          element('loading-title').textContent = 'reading scanned pages on your device';
          element('loading-subtitle').textContent = 'Running offline OCR in your browser';

          const combinedPages: string[] = [];
          if (origPages.length && modPages.length) {
            combinedPages.push(`original p. ${origPages.join(', ')}`, `modified p. ${modPages.join(', ')}`);
          } else {
            const single = origPages.length ? origPages : modPages;
            combinedPages.push(...single.map(String));
          }

          const pageWord = totalOcrNeeded === 1 ? 'page is a scanned image' : 'pages are scanned images';
          const pageLabel = totalOcrNeeded === 1 ? 'page' : 'pages';
          let notice = `${totalOcrNeeded} of ${totalDocPages} ${pageWord} (${pageLabel} ${combinedPages.join('; ')}), so reading ${totalOcrNeeded === 1 ? 'it' : 'them'} cleanly takes a little extra time. Only ${totalOcrNeeded === 1 ? 'that page is' : 'those pages are'} scanned, and everything stays private in your browser.`;
          const tr3Pages = [
            ...(origAnalysisRef?.pages_needing_ocr ?? [])
              .filter((p) => p.reasons.includes('invisible_text_layer'))
              .map((p) => p.page),
            ...(modAnalysisRef?.pages_needing_ocr ?? [])
              .filter((p) => p.reasons.includes('invisible_text_layer'))
              .map((p) => p.page),
          ];
          if (tr3Pages.length > 0) {
            const uniqueList = [...new Set(tr3Pages)].sort((a, b) => a - b);
            const uniqueTr3 = uniqueList.join(', ');
            notice += ` (${uniqueList.length === 1 ? 'Page' : 'Pages'} ${uniqueTr3} ${uniqueList.length === 1 ? 'contains' : 'contain'} a hidden background text layer; scanning the printed image directly ensures nothing stale is trusted.)`;
          }
          element('loading-ocr-text').textContent = notice;
          setHidden('loading-ocr-notice', false);

          if (totalOcrNeeded > 20) {
            const minMin = Math.max(3, Math.floor((totalOcrNeeded * 10) / 60));
            const maxMin = Math.max(minMin + 1, Math.ceil((totalOcrNeeded * 16) / 60));
            element('loading-ocr-advisory').textContent =
              `This large scan (${totalOcrNeeded} pages) may take ${minMin}–${maxMin} minutes on this device; you can cancel anytime without losing your files.`;
            setHidden('loading-ocr-advisory', false);
          }

          const initEta = estimateOcrRemainingSeconds(0, totalOcrNeeded, 0);
          createCountdown = `${initEta}s`;
          element('create-countdown').textContent = `about ${initEta} seconds left`;
          element('create-label').textContent = `creating redline · ${createCountdown}`;
          setLoadingProgress(0, `Scanning page 0 of ${totalOcrNeeded}`);
        },
        buildStaticDocx: (diff, meta) => buildStaticRedlineDocx(diff, meta),
        buildFlowingPdf: (diff, meta) => buildFlowingRedlinePdf(diff, meta),
        checkPdfCompare: (chkInput) => checker.checkPdfCompare(chkInput),
        signal: controller.signal,
      },
    );

    await showPhase1Result(result, pairKind, original.bytes, modified.bytes, details, when);
    judged = true;
    await new Promise((resolve) =>
      setTimeout(resolve, Math.max(0, MIN_CREATING_MS - (performance.now() - started))),
    );
    outcome = () => {
      element('tracked-notice-text').textContent = trackedChangesIn ? TRACKED_NOTICE[trackedChangesIn] : '';
      setHidden('tracked-notice', !trackedChangesIn);
      setHidden('section-changes', !result.released);
      syncViewerModeUi();
      renderExport();
      viewer.scrollTop = 0;
      everything.ready(doc, model ? pages : undefined, model?.stops ?? 0, released?.pairKind === 'docx-docx' ? Number(element('changes-total').textContent) : undefined);
      const { released: found } = result;
      if (model && found) {
        insights.ready(contentOf(doc), (from) => from.buildPdfInsightsDoc(found.diff, { viewerRoot: contentOf(doc), modifiedDocxBytes: modified.kind === 'docx' ? modified.bytes : undefined, meta: { ...names, comparedAt: details.comparedAt, pairKind: `${original.kind}-${modified.kind}` } }));
      }
      renderCounter();
      if (result.released) {
        say('done', 'Done. Every check passed.');
      } else {
        const text = 'The comparison did not pass its checks, so it has been withheld. See the checks.';
        element('withheld-note').textContent = text;
        setHidden('withheld-note', false);
        say('withheld', text);
      }
    };
  } catch (error) {
    const isAbort =
      cancelledByUser ||
      (error !== null && typeof error === 'object' && (error as { name?: unknown }).name === 'AbortError');
    if (isAbort) {
      outcome = () => {
        say('cancelled', 'Comparison cancelled. Your files are kept.');
      };
    } else {
      const message = error instanceof Error ? error.message : String(error);
      const text =
        error instanceof ProducerError
          ? `The documents could not be compared. (${message})`
          : `Something went wrong. (${message})`;
      outcome = () => {
        flowError.textContent = text;
        flowError.hidden = false;
        say('error', text);
      };
    }
  } finally {
    activeAbort = undefined;
    cancelledByUser = false;
    createCountdown = undefined;
    resetLoadingUi();
    running = false;
    const finished = judged;
    if (!finished) clearResults();
    setStage(finished ? 'done' : 'idle');
    outcome?.();
  }
}

async function create(): Promise<void> {
  const { original, modified } = chosen;
  if (!original || !modified || running || validating > 0) return;

  const pairKind = pairKindFor(original.kind, modified.kind);
  if (pairKind !== 'docx-docx') {
    await createPhase1(original, modified, pairKind);
    return;
  }

  running = true;
  clearResults();
  resetLoadingUi();
  setStage('loading');
  say('working', '');
  const started = performance.now();
  let outcome: (() => void) | undefined;
  let stopCreateClock: () => void = () => {};

  try {
    const when = new Date();
    const names = { originalName: displayName(original.file.name), modifiedName: displayName(modified.file.name) };
    // An upload with tracked changes of its own is compared as if they had been accepted, and the user is told.
    const inOriginal = original.hasTrackedChanges;
    const inModified = modified.hasTrackedChanges;
    const trackedChangesIn: 'original' | 'modified' | 'both' | undefined = inOriginal && inModified ? 'both' : inOriginal ? 'original' : inModified ? 'modified' : undefined;
    const details = { ...names, comparedAt: formatComparedAt(when), trackedChangesIn };
    const comparisonId = nextComparisonId++;
    stopCreateClock = startCreateClock(Math.max(original.mainTextBytes, modified.mainTextBytes));
    const result = await runComparison(original.bytes, modified.bytes, details, {
      produce: (a, b) => producer.compare(a, b, 'rust'),
      fallbackProduce: (a, b) => producer.compare(a, b, 'docxodus'),
      makeStatic: (tracked, source, info) => producer.makeStatic(tracked, source, info),
      checkTracked: (input) => checker.checkTrackedChanges(input, comparisonId),
      checkStatic: (input) => checker.checkStaticRedline(input, comparisonId),
    });
    status.dataset.engineMs = String(Math.round(result.engineMs));
    status.dataset.usedFallback = String(Boolean(result.usedFallback));
    await show(result, names, when);
    await new Promise((resolve) => setTimeout(resolve, Math.max(0, MIN_CREATING_MS - (performance.now() - started))));
    outcome = () => {
      element('tracked-notice-text').textContent = trackedChangesIn ? TRACKED_NOTICE[trackedChangesIn] : '';
      setHidden('tracked-notice', !trackedChangesIn);
      setHidden('section-changes', !result.counts);
      applyView();
      applyZoom();
      renderCounter();
      renderExport();
      viewer.scrollTop = 0;
      everything.ready(doc, model ? pages : undefined, model?.stops ?? 0, released?.pairKind === 'docx-docx' ? Number(element('changes-total').textContent) : undefined);
      if (model) insights.ready(contentOf(doc), (from) => from.buildWordInsightsDoc(contentOf(doc), { modifiedDocxBytes: modified.bytes, meta: { ...names, comparedAt: details.comparedAt, pairKind } }));
      renderCounter();
      const count = [result.tracked.file, result.staticRedline.file].filter(Boolean).length;
      if (count === 2) say('done', 'Done. Every check passed.');
      else {
        // Said in plain sight, beside the downloads, as well as to screen readers.
        const text = count === 0 ? 'The redline did not pass its checks, so it has been withheld. See the checks.' : 'One of the two Word files did not pass its checks and has been withheld. See the checks.';
        element('withheld-note').textContent = text;
        setHidden('withheld-note', false);
        // (With no redline to show, the middle of the screen says it.)
        element('withheld-notice-text').textContent = text;
        setHidden('withheld-notice', !model);
        say('withheld', text);
      }
    };
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    const text = error instanceof ProducerError ? `The documents could not be compared. (${message})` : `Something went wrong. (${message})`;
    outcome = () => {
      flowError.textContent = text;
      flowError.hidden = false;
      say('error', text);
    };
  } finally {
    stopCreateClock();
    running = false;
    const finished = !!released;
    if (!finished) clearResults();
    setStage(finished ? 'done' : 'idle');
    outcome?.();
  }
}
/**
 * How long creating a redline usually takes, in seconds, for documents of this size (the larger upload's text
 * part, unpacked, in bytes). Measured on 86 real contracts with a few hundred edits each (2 December 2026): about
 * one second plus twelve for every million bytes; half of them took less, one in ten took over 1.4 times as long.
 * The visitor's own computer does the work, so this is a guide, not a promise.
 */
function createEstimateSeconds(textBytes: number): number {
  return Math.max(3, Math.round(2 + (textBytes / 1_000_000) * 12));
}

/**
 * While a redline is being created: a countdown, on the create button ("creating redline · 8s") and on the
 * creating screen ("about 8 seconds left"). At nought both say "almost done". Returns how to stop.
 */
let createCountdown: string | undefined;
function startCreateClock(textBytes: number): () => void {
  const estimate = createEstimateSeconds(textBytes);
  const started = performance.now();
  const line = element('create-countdown');
  const tick = (): void => {
    const left = estimate - Math.floor((performance.now() - started) / 1000);
    createCountdown = left > 0 ? `${left}s` : 'almost done';
    element('create-label').textContent = `creating redline · ${createCountdown}`;
    line.textContent = left > 0 ? `about ${left} second${left === 1 ? '' : 's'} left` : 'almost done';
  };
  tick();
  const timer = window.setInterval(tick, 1000);
  return () => {
    window.clearInterval(timer);
    createCountdown = undefined;
    line.textContent = '';
  };
}
element('create-cancel').addEventListener('click', () => {
  if (!running || !activeAbort) return;
  cancelledByUser = true;
  activeAbort.abort();
  pdfOcrClient?.terminate();
});
createButton.addEventListener('click', () => void create());
createAgain.addEventListener('click', () => void create());

// ⌘+Enter on a Mac, Ctrl+Enter elsewhere, creates the redline when both files are present.
const onMac = /Mac|iPhone|iPad/.test(navigator.platform);
element('create-hint').textContent = onMac ? '⌘ ↵' : 'Ctrl ↵';
document.addEventListener('keydown', (event) => {
  if (event.key === 'Enter' && (onMac ? event.metaKey : event.ctrlKey) && !event.repeat) {
    event.preventDefault();
    void create();
  }
});

render();
renderExport();
applyView();
