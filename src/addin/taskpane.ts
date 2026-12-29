/**
 * Microsoft Word Add-In / Standalone Task Pane (320px-first).
 *
 * Reuses Redline's exact fail-closed flows (src/app/flow.ts, issues-list-flow.ts,
 * scrub-flow.ts) backed by the independent CheckerClient. Zero persistence:
 * document bytes live only in memory for the lifetime of this pane.
 */
import { ProducerError, runChangedPages, runComparison, runPdf, runPdfComparison, type ChangeCounts, type ComparisonDetails } from '../app/flow';
import { displayName, formatComparedAt } from '../app/format';
import { runIssuesListExport } from '../app/issues-list-flow';
import { renderPdfPagesToRgba } from '../app/pdf-raster';
import { computeStreamingVisualDiff } from '../app/pdf-visual-diff';
import { runScrubDocx } from '../app/scrub-flow';
import { inspectPdfUpload } from '../app/upload-inspect';
import {
  fileKindOf,
  invalidDocxMessage,
  pairKindFor,
  refusalForMeta,
  TRACKED_NOTICE,
  type FileKind,
  type PairKind,
} from '../app/validate-meta';
import { CheckerClient } from '../checker/checker-client';
import { OUTPUT_NAME, reportAsText, type CheckReport, type OutputKind } from '../checker/report';
import { CompareClient } from '../producer/compare-client';
import {
  analyzeLegalInsights,
  buildIssuesList,
  buildIssuesListCsvBytes,
  buildIssuesListDocx,
  extractWordFieldRefs,
  fromPdfCompareOutput,
  fromStaticRedlineDocx,
  type LegalInsightsDoc,
  type LegalInsightsReport,
} from '../producer/legal-intel';
import { buildFlowingRedlinePdf, buildStaticRedlineDocx } from '../producer/local-exporters';
import { PdfCompareClient } from '../producer/pdf-compare-client';
import { PdfOcrClient } from '../producer/pdf-ocr-client';
import type { PdfCompareOutput, VisualDiffBox } from '../producer/pdf-protocol';
import {
  encodeDialogChunks,
  parseDialogEnvelope,
  type DialogEnvelope,
  type DialogViewerPayload,
} from './dialog-channel';
import { browserDownload, detectOfficeHost, type DialogHandle, type OfficeHostAdapter } from './office-bridge';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PDF_MIME = 'application/pdf';
const CSV_MIME = 'text/csv;charset=utf-8';
const TXT_MIME = 'text/plain;charset=utf-8';
const PDF_ENDPOINT = '/api/pdf';

type Role = 'original' | 'modified';
type TabId = 'summary' | 'checks' | 'insights';

interface SlotDoc {
  name: string;
  kind: FileKind;
  bytes: Uint8Array;
  hasTrackedChanges: boolean;
  fromWord?: boolean;
}

interface AddinResultState {
  pairKind: PairKind;
  details: ComparisonDetails;
  counts?: ChangeCounts;
  tracked?: Uint8Array;
  staticRedline?: Uint8Array;
  staticRedlineHtml?: string;
  pdf?: Uint8Array;
  changedPages?: Uint8Array;
  pdfCompare?: {
    diff: PdfCompareOutput;
    visualBoxes: VisualDiffBox[];
    flowingPdf: Uint8Array;
    originalPdf?: Uint8Array;
    modifiedPdf?: Uint8Array;
    targetSide: 'original' | 'modified';
    ocrPageCount: number;
    bannerText?: string;
  };
  modifiedDocxBytes?: Uint8Array;
  insightsDoc?: LegalInsightsDoc;
  insights?: LegalInsightsReport;
  reports: Partial<Record<OutputKind, CheckReport>>;
}

function el<T extends HTMLElement>(id: string): T {
  const node = document.getElementById(id);
  if (!node) throw new Error(`Missing element #${id}`);
  return node as T;
}

const setHidden = (id: string, hidden: boolean): void => void document.getElementById(id)?.toggleAttribute('hidden', hidden);

const formatBytes = (bytes: number): string =>
  bytes < 1024 * 1024 ? `${Math.max(1, Math.round(bytes / 1024))} KB` : `${(bytes / 1024 / 1024).toFixed(1)} MB`;

const producer = new CompareClient();
const checker = new CheckerClient();
let pdfCompareClient: PdfCompareClient | undefined;
let pdfOcrClient: PdfOcrClient | undefined;
const getPdfCompare = (): PdfCompareClient => (pdfCompareClient ??= new PdfCompareClient());
const getPdfOcr = (): PdfOcrClient => (pdfOcrClient ??= new PdfOcrClient());

let host: OfficeHostAdapter = {
  kind: 'standalone',
  hostLabel: 'Browser Preview',
  openDocxInHost: async (bytes, name) => {
    browserDownload(bytes, DOCX_MIME, name);
    return 'downloaded';
  },
  openDialog: async () => {
    throw new Error('Add-in host is still initializing.');
  },
};

const slots: { original?: SlotDoc; modified?: SlotDoc } = {};
let state: AddinResultState | undefined;
let scrubDocxBytes: Uint8Array | undefined;
let scrubDocxName = 'clean-scrubbed.docx';
let activeDialog: DialogHandle | undefined;
let activeAbort: AbortController | undefined;
let running = false;
let outlookAttachSeq = 0;
let scrubAttachSeq = 0;
let outlookRefreshSeq = 0;
let outlookAttachBusy = false;
let scrubAttachBusy = false;
const slotLoadSeq: Record<Role, number> = { original: 0, modified: 0 };

function setError(id: string, message?: string): void {
  const node = el(id);
  node.textContent = message ?? '';
  node.hidden = !message;
}

function renderSlot(role: Role): void {
  const doc = slots[role];
  const btn = el<HTMLButtonElement>(`pick-${role}`);
  const title = el(`title-${role}`);
  const hint = el(`hint-${role}`);
  const browse = el(`browse-${role}`);
  btn.classList.toggle('loaded', !!doc);
  title.title = doc?.name ?? ''; // a long name is cut on the sheet
  if (doc) {
    title.textContent = doc.name;
    const tag = doc.fromWord ? 'Word active doc' : doc.kind.toUpperCase();
    hint.textContent = `${tag} · ${formatBytes(doc.bytes.byteLength)}`;
    browse.textContent = role === 'original' ? 'Replace Original from computer' : 'Replace Modified from computer';
  } else {
    title.textContent = role === 'original' ? 'Original' : 'Modified';
    hint.textContent =
      role === 'original'
        ? 'Drop the earlier .docx or .pdf here'
        : 'Drop the later .docx or .pdf here';
    browse.textContent = role === 'original' ? 'Choose Original from computer' : 'Choose Modified from computer';
  }
  el<HTMLButtonElement>('addin-swap').disabled = running || (!slots.original && !slots.modified);
  el<HTMLButtonElement>('addin-compare').disabled = running || !slots.original || !slots.modified;
}

function switchTab(tab: TabId): void {
  for (const id of ['summary', 'checks', 'insights'] as const) {
    const selected = id === tab;
    el<HTMLButtonElement>(`tab-btn-${id}`).setAttribute('aria-selected', String(selected));
    setHidden(`tab-${id}`, !selected);
  }
}

async function ingestBytes(
  role: Role,
  name: string,
  bytes: Uint8Array,
  fromWord = false,
  expectedSeq?: number,
): Promise<boolean> {
  const seq = expectedSeq ?? ++slotLoadSeq[role];
  setError(`error-${role}`);
  const metaError = refusalForMeta({ name, size: bytes.byteLength }, role);
  if (metaError) {
    if (slotLoadSeq[role] === seq) setError(`error-${role}`, metaError);
    return false;
  }
  const kind = fileKindOf(name);
  if (!kind) {
    if (slotLoadSeq[role] === seq) setError(`error-${role}`, `Only .docx and .pdf files are supported.`);
    return false;
  }

  let hasTrackedChanges = false;
  if (kind === 'docx') {
    const inspect = await producer.inspectUpload(bytes);
    if (slotLoadSeq[role] !== seq) return false;
    if (!inspect.valid) {
      setError(`error-${role}`, invalidDocxMessage(role));
      return false;
    }
    hasTrackedChanges = inspect.hasTrackedChanges;
  } else {
    const inspect = await inspectPdfUpload(bytes, role);
    if (slotLoadSeq[role] !== seq) return false;
    if (!inspect.valid) {
      setError(`error-${role}`, inspect.refusal);
      return false;
    }
  }

  if (slotLoadSeq[role] !== seq) return false;
  slots[role] = { name: displayName(name), kind, bytes, hasTrackedChanges, fromWord };
  renderSlot(role);
  return true;
}

async function handleFileInput(role: Role, file: File): Promise<void> {
  const seq = ++slotLoadSeq[role];
  const bytes = new Uint8Array(await file.arrayBuffer());
  if (slotLoadSeq[role] !== seq) return;
  await ingestBytes(role, file.name, bytes, false, seq);
}

async function refreshActiveWordDoc(): Promise<void> {
  if (!host.readActiveDocument) return;
  const seq = ++slotLoadSeq.modified;
  const statusEl = el('word-status');
  statusEl.textContent = 'Reading active Word document…';
  try {
    const doc = await host.readActiveDocument((done, total) => {
      if (slotLoadSeq.modified === seq) statusEl.textContent = `Reading slice ${done} of ${total}…`;
    });
    if (slotLoadSeq.modified !== seq) return;
    const ok = await ingestBytes('modified', doc.name, doc.bytes, true, seq);
    if (slotLoadSeq.modified !== seq) return;
    statusEl.textContent = ok ? `Loaded "${doc.name}" (${formatBytes(doc.bytes.byteLength)}) into Modified.` : 'Could not validate active Word document.';
  } catch (error) {
    if (slotLoadSeq.modified !== seq) return;
    statusEl.textContent = error instanceof Error ? error.message : String(error);
  }
}

function renderChecksPanel(): void {
  const list = el('checks-list');
  list.replaceChildren();
  const reports = state?.reports ?? {};
  const entries = Object.values(reports).filter((r): r is CheckReport => !!r);
  if (entries.length === 0) {
    setHidden('download-check-report', true);
    return;
  }

  for (const report of entries) {
    const group = document.createElement('div');
    group.className = 'rl-addin-checkgroup';

    const head = document.createElement('div');
    head.className = 'rl-addin-checkhead';
    const title = document.createElement('span');
    title.textContent = OUTPUT_NAME[report.output];
    const verdict = document.createElement('span');
    verdict.textContent = report.passed ? 'Passed' : 'Failed';
    verdict.dataset.passed = String(report.passed);
    head.append(title, verdict);

    const ul = document.createElement('ul');
    ul.className = 'rl-addin-checklist';
    for (const check of report.checks) {
      const li = document.createElement('li');
      li.dataset.passed = String(check.passed);
      li.textContent = `${check.passed ? '✓' : '✕'} ${check.title}`;
      if (!check.passed && check.failure?.message) {
        const detail = document.createElement('div');
        detail.textContent = check.failure.message;
        li.append(detail);
      }
      ul.append(li);
    }

    group.append(head, ul);
    list.append(group);
  }
  setHidden('download-check-report', false);
}

function renderInsightsPanel(): void {
  const container = el('insights-content');
  container.replaceChildren();
  const insights = state?.insights;
  if (!insights) {
    const p = document.createElement('p');
    p.className = 'rl-addin-micro';
    p.textContent = 'No insights available for this comparison.';
    container.append(p);
    setHidden('copy-insights-digest', true);
    return;
  }

  const sections: Array<{ title: string; items: string[] }> = [
    {
      title: `Figures & Dates (${insights.counts.figures})`,
      items: insights.figures.slice(0, 12).map((f) => `${f.before ?? '—'} → ${f.after ?? '—'} (p. ${f.jump.page})`),
    },
    {
      title: `Defined-Term Ripples (${insights.counts.definedTerms})`,
      items: insights.definedTerms.slice(0, 12).map((t) => `"${t.term}" (${t.usageCount} uses)`),
    },
    {
      title: `Cross-References (${insights.counts.crossRefs})`,
      items: insights.crossRefs.slice(0, 12).map((c) => `${c.referenceText}: ${c.reason}`),
    },
  ];

  for (const section of sections) {
    const box = document.createElement('div');
    box.className = 'rl-addin-insight-group';
    const h = document.createElement('h3');
    h.className = 'rl-addin-subhead';
    h.textContent = section.title;
    box.append(h);

    if (section.items.length === 0) {
      const empty = document.createElement('p');
      empty.className = 'rl-addin-micro';
      empty.textContent = 'None detected.';
      box.append(empty);
    } else {
      const ul = document.createElement('ul');
      ul.className = 'rl-addin-insight-list';
      for (const item of section.items) {
        const li = document.createElement('li');
        li.className = 'rl-addin-insight-item';
        li.textContent = item;
        ul.append(li);
      }
      box.append(ul);
    }
    container.append(box);
  }
  setHidden('copy-insights-digest', false);
}

function renderResults(): void {
  if (!state) {
    setHidden('results-section', true);
    return;
  }
  setHidden('results-section', false);

  el('count-ins').textContent = String(state.counts?.insertions ?? 0);
  el('count-del').textContent = String(state.counts?.deletions ?? 0);
  el('count-mov').textContent = String(state.counts?.moves ?? 0);
  el('count-fmt').textContent = String(state.counts?.formattingChanges ?? 0);

  const staticOk = !!state.staticRedline;
  const pdfOk = !!state.pdfCompare?.flowingPdf;
  const verdictEl = el('summary-verdict');
  if (staticOk || pdfOk) {
    const allReports = Object.values(state.reports).filter((r): r is CheckReport => !!r);
    const totalChecks = allReports.reduce((s, r) => s + r.checks.length, 0);
    const passedChecks = allReports.reduce((s, r) => s + r.checks.filter((c) => c.passed).length, 0);
    const allPass = passedChecks === totalChecks && totalChecks > 0;
    verdictEl.dataset.passed = String(allPass);
    verdictEl.textContent = allPass ? `All ${totalChecks} independent checks passed` : `${passedChecks} / ${totalChecks} checks passed`;
  } else {
    verdictEl.dataset.passed = 'false';
    verdictEl.textContent = 'Output withheld — inspect Checks tab for details.';
  }

  setHidden('open-viewer', !(state.staticRedlineHtml || state.pdfCompare));

  const isWord = host.kind === 'word';
  setHidden('word-open-actions', !isWord || (!state.staticRedline && !state.tracked));
  setHidden('open-static-in-word', !isWord || !state.staticRedline);
  setHidden('open-tracked-in-word', !isWord || !state.tracked);

  setHidden('export-static', !state.staticRedline);
  setHidden('export-tracked', !state.tracked);
  setHidden('export-pdf', !(state.staticRedline || state.pdfCompare?.flowingPdf));
  setHidden('export-pdf-changed', !(state.pdf && state.staticRedline));
  setHidden('export-issues-docx', !state.staticRedline);
  setHidden('export-issues-csv', !state.staticRedline);

  const isOutlookCompose = host.kind === 'outlook' && host.outlookMode === 'compose';
  const hasIssuesList = Boolean(state.staticRedline && state.insightsDoc && state.insights);
  const hasAnyAttach = Boolean(state.staticRedline || state.tracked || state.pdfCompare?.flowingPdf);
  setHidden('outlook-attach-actions', !isOutlookCompose || !hasAnyAttach);
  setHidden('attach-static-email', !isOutlookCompose || !state.staticRedline);
  setHidden('attach-tracked-email', !isOutlookCompose || !state.tracked);
  setHidden('attach-pdf-email', !isOutlookCompose || !(state.staticRedline || state.pdfCompare?.flowingPdf));
  setHidden('attach-issues-docx-email', !isOutlookCompose || !hasIssuesList);
  setHidden('attach-issues-csv-email', !isOutlookCompose || !hasIssuesList);
  setHidden('outlook-attach-status', true);

  const pdfNote = el('export-pdf-note');
  if (state.pairKind === 'docx-docx') {
    pdfNote.textContent = 'Making a PDF for a Word comparison sends the checked static redline to our server, where it is deleted immediately after conversion.';
  } else {
    pdfNote.textContent = 'All PDF exports for this comparison are created and verified privately inside your browser.';
  }

  renderChecksPanel();
  renderInsightsPanel();
}

function setRunning(active: boolean, text = ''): void {
  running = active;
  setHidden('compare-spinner', !active);
  el('compare-label').textContent = active ? 'Comparing…' : 'Create Redline';
  el<HTMLButtonElement>('addin-compare').disabled = active || !slots.original || !slots.modified;
  el<HTMLButtonElement>('addin-swap').disabled = active || (!slots.original && !slots.modified);
  setHidden('compare-progress', !active || !text);
  el('compare-progress-text').textContent = text;
}

async function runAddinComparison(): Promise<void> {
  if (!slots.original || !slots.modified || running) return;
  outlookAttachSeq++;
  resetOutlookAttachBusy();
  activeDialog?.close();
  const orig = slots.original;
  const mod = slots.modified;
  const pairKind = pairKindFor(orig.kind, mod.kind);
  const trackedChangesIn: ComparisonDetails['trackedChangesIn'] =
    orig.hasTrackedChanges && mod.hasTrackedChanges
      ? 'both'
      : orig.hasTrackedChanges
        ? 'original'
        : mod.hasTrackedChanges
          ? 'modified'
          : undefined;
  const details: ComparisonDetails = {
    originalName: orig.name,
    modifiedName: mod.name,
    comparedAt: formatComparedAt(new Date()),
    trackedChangesIn,
  };

  setError('flow-error');
  setError('export-status');
  const noticeEl = el('tracked-notice');
  if (trackedChangesIn) {
    noticeEl.textContent = TRACKED_NOTICE[trackedChangesIn];
    noticeEl.hidden = false;
  } else {
    noticeEl.hidden = true;
  }

  activeAbort?.abort();
  activeAbort = new AbortController();
  const signal = activeAbort.signal;
  setHidden('compare-cancel', true);
  setRunning(true, pairKind === 'docx-docx' ? 'Comparing Word documents locally…' : 'Analyzing PDF layout locally…');

  try {
    if (pairKind === 'docx-docx') {
      const result = await runComparison(orig.bytes, mod.bytes, details, {
        produce: async (o, m) => producer.compare(o, m, 'rust'),
        fallbackProduce: async (o, m) => producer.compare(o, m, 'docxodus'),
        makeStatic: async (tc, o, d) => producer.makeStatic(tc, o, d),
        checkTracked: (input) => checker.checkTrackedChanges(input),
        checkStatic: (input) => checker.checkStaticRedline(input),
      });

      const reports: Partial<Record<OutputKind, CheckReport>> = {
        'tracked-changes': result.tracked.report,
        'static-redline': result.staticRedline.report,
      };
      let staticRedlineHtml: string | undefined;
      let insightsDoc: LegalInsightsDoc | undefined;
      let insights: LegalInsightsReport | undefined;
      if (result.staticRedline.file) {
        try {
          staticRedlineHtml = await producer.renderHtml(result.staticRedline.file, 'rust');
        } catch {
          staticRedlineHtml = await producer.renderHtml(result.staticRedline.file, 'docxodus');
        }
        const wordFieldRefs = await extractWordFieldRefs(mod.bytes);
        insightsDoc = await fromStaticRedlineDocx(result.staticRedline.file, {
          wordFieldRefs,
          meta: { originalName: details.originalName, modifiedName: details.modifiedName, comparedAt: details.comparedAt },
        });
        insights = analyzeLegalInsights(insightsDoc);
      }

      state = {
        pairKind,
        details,
        counts: result.counts,
        tracked: result.tracked.file,
        staticRedline: result.staticRedline.file,
        staticRedlineHtml,
        modifiedDocxBytes: mod.bytes,
        insightsDoc,
        insights,
        reports,
      };
    } else {
      const pdfComp = getPdfCompare();
      let ocrPagesTotal = 0;
      const result = await runPdfComparison(
        {
          original: orig.bytes,
          modified: mod.bytes,
          originalKind: orig.kind,
          modifiedKind: mod.kind,
          details,
        },
        {
          analyzePdf: (pdf) => pdfComp.analyzePdf(pdf),
          extractDocxIr: (docx) => pdfComp.extractDocxIr(docx),
          compareIr: (input) => pdfComp.compareIr(input),
          onOcrNeeded: ({ totalPages }) => {
            ocrPagesTotal = totalPages;
            setHidden('compare-cancel', false);
            el('compare-progress-text').textContent = `Running local OCR on ${totalPages} scanned page(s)…`;
          },
          rasterizePages: async function* (pdf, pageNumbers, sig) {
            for await (const frame of renderPdfPagesToRgba(pdf, pageNumbers, { signal: sig })) {
              yield {
                page: frame.page,
                width: frame.width,
                height: frame.height,
                pdfWidthPt: frame.pdfWidthPt,
                pdfHeightPt: frame.pdfHeightPt,
                rgba: frame.rgba,
              };
            }
          },
          ocrPages: (frames, sig) =>
            getPdfOcr().ocrPages(
              frames,
              {
                onPageDone: (p) => {
                  el('compare-progress-text').textContent = `OCR page ${p.completedPages} of ${p.totalPages ?? ocrPagesTotal}…`;
                },
              },
              sig,
            ),
          runVisualDiff: async ({ originalPdf, modifiedPdf, origAnalysis, modAnalysis, diff, signal: sig }) => {
            const vis = await computeStreamingVisualDiff(originalPdf, modifiedPdf, origAnalysis, modAnalysis, diff, {}, sig);
            return { boxes: vis.boxes, auditedPairs: vis.auditedPairs };
          },
          buildStaticDocx: (diff, meta) => buildStaticRedlineDocx(diff, meta),
          buildFlowingPdf: (diff, meta) => buildFlowingRedlinePdf(diff, meta),
          checkPdfCompare: (input) => checker.checkPdfCompare(input),
          signal,
        },
      );

      const reports: Partial<Record<OutputKind, CheckReport>> = {
        'pdf-compare': result.report,
      };
      if (result.released) {
        const diff = result.released.diff;
        const counts: ChangeCounts = {
          insertions: diff.counts.insertions,
          deletions: diff.counts.deletions,
          moves: diff.counts.moves,
          formattingChanges: 0,
        };
        const insightsDoc = fromPdfCompareOutput(diff, {
          meta: { originalName: details.originalName, modifiedName: details.modifiedName, comparedAt: details.comparedAt },
        });
        const insights = analyzeLegalInsights(insightsDoc);
        state = {
          pairKind,
          details,
          counts,
          staticRedline: result.released.staticDocx,
          modifiedDocxBytes: mod.kind === 'docx' ? mod.bytes : undefined,
          pdf: result.released.flowingPdf,
          pdfCompare: {
            diff,
            visualBoxes: result.released.visualBoxes,
            flowingPdf: result.released.flowingPdf,
            originalPdf: orig.kind === 'pdf' ? orig.bytes : undefined,
            modifiedPdf: mod.kind === 'pdf' ? mod.bytes : undefined,
            targetSide: result.released.targetSide,
            ocrPageCount: ocrPagesTotal,
            bannerText:
              ocrPagesTotal > 0
                ? `Scanned text was read on ${ocrPagesTotal} page(s) using local OCR. Switch to Original Pages to inspect highlights.`
                : undefined,
          },
          insightsDoc,
          insights,
          reports,
        };
      } else {
        state = {
          pairKind,
          details,
          reports,
        };
      }
    }

    renderResults();
    switchTab(state.staticRedline || state.pdfCompare ? 'summary' : 'checks');
  } catch (error) {
    if (error instanceof DOMException && error.name === 'AbortError') {
      setError('flow-error', 'Comparison cancelled.');
    } else if (error instanceof ProducerError) {
      setError('flow-error', error.message);
    } else {
      setError('flow-error', error instanceof Error ? error.message : String(error));
    }
  } finally {
    setHidden('compare-cancel', true);
    setRunning(false);
    activeAbort = undefined;
  }
}

async function openViewerDialog(): Promise<void> {
  if (!state) return;
  const dialogState = state;
  setError('export-status');
  activeDialog?.close();
  const sessionId = crypto.randomUUID();

  let pendingPayload: DialogViewerPayload | undefined = {
    pairKind: dialogState.pairKind,
    hostKind: host.kind,
    originalName: dialogState.details.originalName,
    modifiedName: dialogState.details.modifiedName,
    comparedAt: dialogState.details.comparedAt,
    trackedChangesIn: dialogState.details.trackedChangesIn,
    counts: dialogState.counts,
    staticRedlineHtml: dialogState.staticRedlineHtml,
    staticRedlineDocx: dialogState.staticRedline,
    trackedChangesDocx: dialogState.tracked,
    modifiedDocxBytes: dialogState.modifiedDocxBytes,
    pdfCompare: dialogState.pdfCompare,
    reports: dialogState.reports,
  };

  try {
    const dialog = await host.openDialog(`/addin/dialog#session=${encodeURIComponent(sessionId)}`, { width: 85, height: 85 });
    activeDialog = dialog;
    let sent = false;

    const offMsg = dialog.onMessage(async (raw) => {
      const envelope = parseDialogEnvelope(raw);
      if (!envelope || envelope.sessionId !== sessionId) return;
      if (envelope.type === 'ready' && !sent && pendingPayload) {
        sent = true;
        const toSend = pendingPayload;
        pendingPayload = undefined;
        for (const chunk of encodeDialogChunks(sessionId, toSend)) {
          dialog.postMessage(chunk);
        }
      } else if (envelope.type === 'open-in-word') {
        if (envelope.format !== 'static' && envelope.format !== 'tracked') {
          const reply: DialogEnvelope = {
            type: 'open-in-word-result',
            sessionId,
            format: 'static',
            outcome: 'error',
            message: 'Unsupported document format requested.',
          };
          dialog.postMessage(JSON.stringify(reply));
          return;
        }
        if (activeDialog !== dialog || state !== dialogState) {
          const reply: DialogEnvelope = {
            type: 'open-in-word-result',
            sessionId,
            format: envelope.format,
            outcome: 'error',
            message: 'This viewer belongs to an older comparison. Please reopen the viewer.',
          };
          dialog.postMessage(JSON.stringify(reply));
          return;
        }
        const bytes = envelope.format === 'tracked' ? dialogState.tracked : dialogState.staticRedline;
        const name = envelope.format === 'tracked' ? 'redline-tracked.docx' : 'redline-static.docx';
        if (!bytes) {
          const reply: DialogEnvelope = {
            type: 'open-in-word-result',
            sessionId,
            format: envelope.format,
            outcome: 'error',
            message: 'That Word file is not available or did not pass checks.',
          };
          dialog.postMessage(JSON.stringify(reply));
          return;
        }
        try {
          const outcome = await host.openDocxInHost(bytes, name);
          const reply: DialogEnvelope = { type: 'open-in-word-result', sessionId, format: envelope.format, outcome };
          dialog.postMessage(JSON.stringify(reply));
        } catch (err) {
          const reply: DialogEnvelope = {
            type: 'open-in-word-result',
            sessionId,
            format: envelope.format,
            outcome: 'error',
            message: err instanceof Error ? err.message : String(err),
          };
          dialog.postMessage(JSON.stringify(reply));
        }
      }
    });

    dialog.onClosed(() => {
      pendingPayload = undefined;
      offMsg();
      if (activeDialog === dialog) activeDialog = undefined;
    });
  } catch (error) {
    pendingPayload = undefined;
    setError('export-status', error instanceof Error ? error.message : String(error));
  }
}

async function handleExportIssuesList(format: 'docx' | 'csv'): Promise<void> {
  const currentState = state;
  if (!currentState?.staticRedline || !currentState.insightsDoc || !currentState.insights) return;
  setError('export-status', `Building and verifying Issues List (.${format})…`);
  try {
    const summary = buildIssuesList(currentState.insightsDoc, currentState.insights, {
      filter: 'all',
      meta: {
        originalName: currentState.details.originalName,
        modifiedName: currentState.details.modifiedName,
        comparedAt: currentState.details.comparedAt,
      },
    });
    const result = await runIssuesListExport(
      {
        staticRedlineDocx: currentState.staticRedline,
        originalName: currentState.details.originalName,
        modifiedName: currentState.details.modifiedName,
        format,
        summary,
      },
      {
        buildDocx: (s) => buildIssuesListDocx(s),
        buildCsv: (s) => buildIssuesListCsvBytes(s),
        checkIssuesList: (input) => checker.checkIssuesList(input),
      },
    );
    if (state !== currentState) return;
    currentState.reports['issues-list'] = result.report;
    renderChecksPanel();

    if (format === 'docx' && result.docx) {
      browserDownload(result.docx, DOCX_MIME, 'redline-issues-list.docx');
      setError('export-status');
    } else if (format === 'csv' && result.csv) {
      browserDownload(result.csv, CSV_MIME, 'redline-issues-list.csv');
      setError('export-status');
    } else {
      setError('export-status', 'Issues List withheld by the independent Checker. See Checks tab.');
    }
  } catch (error) {
    if (state !== currentState) return;
    setError('export-status', error instanceof Error ? error.message : String(error));
  }
}

async function handleDownloadPdf(changedOnly: boolean): Promise<void> {
  const currentState = state;
  if (!currentState) return;
  if (currentState.pdfCompare?.flowingPdf && !changedOnly) {
    browserDownload(currentState.pdfCompare.flowingPdf, PDF_MIME, 'redline-flowing.pdf');
    return;
  }
  if (!currentState.staticRedline) return;

  if (changedOnly && currentState.pdf) {
    setError('export-status', 'Building changed-pages PDF…');
    const result = await runChangedPages(currentState.staticRedline, currentState.pdf, {
      cut: (pdf, staticDocx) => producer.changedPages(pdf, staticDocx),
      check: (input) => checker.checkChangedPages(input),
    });
    if (state !== currentState) return;
    currentState.reports['changed-pages-pdf'] = result.report;
    renderChecksPanel();
    if (result.file) {
      browserDownload(result.file, PDF_MIME, 'redline-changed-pages.pdf');
      setError('export-status');
    } else if (result.none) {
      setError('export-status', 'No changed pages found in this PDF.');
    } else {
      setError('export-status', 'Changed-pages PDF withheld by the independent Checker. See Checks tab.');
    }
    return;
  }

  setError('export-status', 'Converting static redline to PDF…');
  const result = await runPdf(currentState.staticRedline, {
    convert: async (docx) => {
      const printCopy = await producer.makePrintCopy(docx);
      const response = await fetch(PDF_ENDPOINT, {
        method: 'POST',
        headers: { 'Content-Type': DOCX_MIME },
        body: new Blob([printCopy.slice().buffer]),
      });
      if (!response.ok) throw new Error(await response.text());
      return new Uint8Array(await response.arrayBuffer());
    },
    check: (input) => checker.checkPdfComplete(input),
  });
  if (state !== currentState) return;
  currentState.reports.pdf = result.report;
  renderChecksPanel();
  if (result.file) {
    currentState.pdf = result.file;
    setHidden('export-pdf-changed', false);
    browserDownload(result.file, PDF_MIME, 'redline.pdf');
    setError('export-status');
  } else {
    setError('export-status', result.report.checks[0]?.failure?.message || 'PDF conversion failed.');
  }
}

async function runActiveDocScrub(provided?: { name: string; bytes: Uint8Array }): Promise<void> {
  scrubAttachSeq++;
  resetScrubAttachBusy();
  setError('scrub-error');
  setHidden('scrub-result', true);
  setScrubAttachStatus();
  scrubDocxBytes = undefined;

  let target = provided;
  if (!target && host.readActiveDocument) {
    try {
      const doc = await host.readActiveDocument();
      target = { name: doc.name, bytes: doc.bytes };
    } catch (error) {
      setError('scrub-error', error instanceof Error ? error.message : String(error));
      return;
    }
  }
  if (!target) {
    if (slots.modified?.kind === 'docx') {
      target = { name: slots.modified.name, bytes: slots.modified.bytes };
    } else if (slots.original?.kind === 'docx') {
      target = { name: slots.original.name, bytes: slots.original.bytes };
    } else {
      el<HTMLInputElement>('scrub-file').click();
      return;
    }
  }

  const removeHiddenText = el<HTMLInputElement>('scrub-remove-hidden').checked;
  const btn = el<HTMLButtonElement>('scrub-run');
  btn.disabled = true;
  btn.textContent = 'Scrubbing & checking…';

  try {
    const result = await runScrubDocx(
      { originalDocx: target.bytes, removeHiddenText },
      {
        scrubDocx: (bytes, opts) => producer.scrubDocx(bytes, opts),
        checkScrubbedDocx: (input) => checker.checkScrubbedDocx(input),
      },
    );

    if (state) {
      state.reports['scrubbed-docx'] = result.checkReport;
      renderChecksPanel();
    }

    const total = result.checkReport.checks.length;
    const passed = result.checkReport.checks.filter((c) => c.passed).length;
    const verdict = el('scrub-verdict');
    verdict.dataset.passed = String(Boolean(result.docx));
    verdict.textContent = result.docx
      ? `${passed} / ${total} checks passed — ready`
      : `${passed} / ${total} checks passed — withheld`;
    el('scrub-summary').textContent = result.scrubReport.summary;
    setHidden('scrub-result', false);

    if (result.docx) {
      scrubDocxBytes = result.docx;
      const stem = target.name.replace(/\.docx$/i, '');
      scrubDocxName = `${stem}-clean.docx`;
      setHidden('scrub-open-word', host.kind !== 'word');
      setHidden('scrub-attach-email', !(host.kind === 'outlook' && host.outlookMode === 'compose'));
      setHidden('scrub-attach-status', true);
      setHidden('scrub-download', false);
    } else {
      setHidden('scrub-open-word', true);
      setHidden('scrub-attach-email', true);
      setHidden('scrub-attach-status', true);
      setHidden('scrub-download', true);
      const firstFail = result.checkReport.checks.find((c) => !c.passed)?.failure?.message;
      if (firstFail) setError('scrub-error', firstFail);
    }
  } catch (error) {
    setError('scrub-error', error instanceof Error ? error.message : String(error));
  } finally {
    btn.disabled = false;
    btn.textContent = host.kind === 'word' ? 'Scrub Active Document' : 'Scrub Word Document';
  }
}

function setOutlookAttachStatus(message?: string): void {
  const node = el('outlook-attach-status');
  node.textContent = message ?? '';
  node.hidden = !message;
}

function setScrubAttachStatus(message?: string): void {
  const node = el('scrub-attach-status');
  node.textContent = message ?? '';
  node.hidden = !message;
}

const OUTLOOK_ATTACH_BUTTON_IDS = [
  'attach-static-email',
  'attach-tracked-email',
  'attach-pdf-email',
  'attach-issues-docx-email',
  'attach-issues-csv-email',
] as const;

function setOutlookAttachButtonsDisabled(disabled: boolean): void {
  for (const id of OUTLOOK_ATTACH_BUTTON_IDS) {
    el<HTMLButtonElement>(id).disabled = disabled;
  }
}

function resetOutlookAttachBusy(): void {
  outlookAttachBusy = false;
  setOutlookAttachButtonsDisabled(false);
}

function resetScrubAttachBusy(): void {
  scrubAttachBusy = false;
  el<HTMLButtonElement>('scrub-attach-email').disabled = false;
}

async function attachVerifiedBytes(
  bytes: Uint8Array,
  fileName: string,
  channel: 'outlook' | 'scrub',
  existingSeq?: number,
): Promise<void> {
  const onStatus = channel === 'outlook' ? setOutlookAttachStatus : setScrubAttachStatus;
  if (!host.attachFileToEmail) {
    onStatus('Attaching files is only available in Outlook Compose mode.');
    return;
  }
  const ownsBusy = existingSeq === undefined;
  if (ownsBusy) {
    if (channel === 'outlook') {
      if (outlookAttachBusy) return;
      outlookAttachBusy = true;
      setOutlookAttachButtonsDisabled(true);
    } else {
      if (scrubAttachBusy) return;
      scrubAttachBusy = true;
      el<HTMLButtonElement>('scrub-attach-email').disabled = true;
    }
  }
  const seq = existingSeq ?? (channel === 'outlook' ? ++outlookAttachSeq : ++scrubAttachSeq);
  const isCurrent = (): boolean =>
    channel === 'outlook' ? outlookAttachSeq === seq : scrubAttachSeq === seq;
  onStatus(`Attaching "${fileName}"…`);
  try {
    await host.attachFileToEmail(bytes, fileName);
    if (!isCurrent()) return;
    onStatus(`Attached "${fileName}" to your email draft.`);
  } catch (error) {
    if (!isCurrent()) return;
    onStatus(error instanceof Error ? error.message : String(error));
  } finally {
    if (ownsBusy && isCurrent()) {
      if (channel === 'outlook') resetOutlookAttachBusy();
      else resetScrubAttachBusy();
    }
  }
}

async function handleAttachIssuesList(format: 'docx' | 'csv'): Promise<void> {
  const currentState = state;
  if (outlookAttachBusy || !currentState?.staticRedline || !currentState.insightsDoc || !currentState.insights) return;
  const seq = ++outlookAttachSeq;
  outlookAttachBusy = true;
  setOutlookAttachButtonsDisabled(true);
  setOutlookAttachStatus(`Building and checking Issues List (.${format})…`);
  try {
    const summary = buildIssuesList(currentState.insightsDoc, currentState.insights, {
      filter: 'all',
      meta: {
        originalName: currentState.details.originalName,
        modifiedName: currentState.details.modifiedName,
        comparedAt: currentState.details.comparedAt,
      },
    });
    const result = await runIssuesListExport(
      {
        staticRedlineDocx: currentState.staticRedline,
        originalName: currentState.details.originalName,
        modifiedName: currentState.details.modifiedName,
        format,
        summary,
      },
      {
        buildDocx: (s) => buildIssuesListDocx(s),
        buildCsv: (s) => buildIssuesListCsvBytes(s),
        checkIssuesList: (input) => checker.checkIssuesList(input),
      },
    );
    if (state !== currentState || outlookAttachSeq !== seq) return;
    currentState.reports['issues-list'] = result.report;
    renderChecksPanel();

    const fileBytes = format === 'docx' ? result.docx : result.csv;
    const fileName = format === 'docx' ? 'redline-issues-list.docx' : 'redline-issues-list.csv';
    if (!fileBytes) {
      setOutlookAttachStatus('Issues List withheld by the independent Checker. See Checks tab.');
      return;
    }
    await attachVerifiedBytes(fileBytes, fileName, 'outlook', seq);
  } catch (error) {
    if (state !== currentState || outlookAttachSeq !== seq) return;
    setOutlookAttachStatus(error instanceof Error ? error.message : String(error));
  } finally {
    if (outlookAttachSeq === seq) resetOutlookAttachBusy();
  }
}

async function handleAttachPdf(): Promise<void> {
  const currentState = state;
  if (outlookAttachBusy || !currentState) return;
  if (currentState.pdfCompare?.flowingPdf) {
    await attachVerifiedBytes(currentState.pdfCompare.flowingPdf, 'redline-flowing.pdf', 'outlook');
    return;
  }
  if (currentState.pdf) {
    await attachVerifiedBytes(currentState.pdf, 'redline.pdf', 'outlook');
    return;
  }
  if (!currentState.staticRedline) return;
  const seq = ++outlookAttachSeq;
  outlookAttachBusy = true;
  setOutlookAttachButtonsDisabled(true);
  setOutlookAttachStatus('Converting static redline to PDF…');
  try {
    const result = await runPdf(currentState.staticRedline, {
      convert: async (docx) => {
        const printCopy = await producer.makePrintCopy(docx);
        const response = await fetch(PDF_ENDPOINT, {
          method: 'POST',
          headers: { 'Content-Type': DOCX_MIME },
          body: new Blob([printCopy.slice().buffer]),
        });
        if (!response.ok) throw new Error(await response.text());
        return new Uint8Array(await response.arrayBuffer());
      },
      check: (input) => checker.checkPdfComplete(input),
    });
    if (state !== currentState || outlookAttachSeq !== seq) return;
    currentState.reports.pdf = result.report;
    renderChecksPanel();
    if (!result.file) {
      setOutlookAttachStatus(result.report.checks[0]?.failure?.message || 'PDF conversion failed.');
      return;
    }
    currentState.pdf = result.file;
    setHidden('export-pdf-changed', false);
    await attachVerifiedBytes(result.file, 'redline.pdf', 'outlook', seq);
  } catch (error) {
    if (state !== currentState || outlookAttachSeq !== seq) return;
    setOutlookAttachStatus(error instanceof Error ? error.message : String(error));
  } finally {
    if (outlookAttachSeq === seq) resetOutlookAttachBusy();
  }
}

async function loadOutlookAttachmentIntoSlot(attachmentId: string, role: Role): Promise<boolean> {
  if (!host.readEmailAttachment) return false;
  const seq = ++slotLoadSeq[role];
  const statusEl = el('outlook-status');
  statusEl.textContent = `Loading attachment into ${role === 'original' ? 'Original' : 'Modified'}…`;
  try {
    const doc = await host.readEmailAttachment(attachmentId);
    if (slotLoadSeq[role] !== seq) return false;
    const ok = await ingestBytes(role, doc.name, doc.bytes, false, seq);
    if (slotLoadSeq[role] !== seq) return false;
    statusEl.textContent = ok
      ? `Loaded "${doc.name}" into ${role === 'original' ? 'Original' : 'Modified'}.`
      : `Could not validate "${doc.name}".`;
    return ok;
  } catch (error) {
    if (slotLoadSeq[role] !== seq) return false;
    statusEl.textContent = error instanceof Error ? error.message : String(error);
    return false;
  }
}

async function refreshOutlookAttachments(): Promise<void> {
  if (!host.listEmailAttachments) return;
  const myRefreshSeq = ++outlookRefreshSeq;
  const statusEl = el('outlook-status');
  const listEl = el('outlook-attachments-list');
  const compareTwoBtn = el<HTMLButtonElement>('outlook-compare-two');
  listEl.replaceChildren();
  compareTwoBtn.hidden = true;
  compareTwoBtn.disabled = false;

  let all;
  try {
    all = await host.listEmailAttachments();
  } catch (error) {
    if (myRefreshSeq !== outlookRefreshSeq) return;
    statusEl.textContent = error instanceof Error ? error.message : String(error);
    return;
  }
  if (myRefreshSeq !== outlookRefreshSeq) return;

  const visible = all.filter((a) => a.status !== 'inline');
  const supported = visible.filter((a) => a.status === 'supported');

  for (const att of visible) {
    const li = document.createElement('li');
    li.className = 'rl-addin-att-item';
    li.dataset.status = att.status;

    const meta = document.createElement('div');
    meta.className = 'rl-addin-att-meta';
    const name = document.createElement('span');
    name.className = 'rl-addin-att-name';
    name.textContent = att.name;
    meta.append(name);
    if (att.size > 0) {
      const size = document.createElement('span');
      size.className = 'rl-addin-att-size';
      size.textContent = formatBytes(att.size);
      meta.append(size);
    }

    if (att.reason) {
      const warn = document.createElement('span');
      warn.className = 'rl-addin-att-warn';
      warn.textContent = att.reason;
      meta.append(warn);
    }
    li.append(meta);

    if (att.status === 'supported') {
      const actions = document.createElement('div');
      actions.className = 'rl-addin-att-actions';
      for (const role of ['original', 'modified'] as const) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'rl-btn rl-addin-outline';
        btn.textContent = role === 'original' ? 'Use as Original' : 'Use as Modified';
        btn.addEventListener('click', () => void loadOutlookAttachmentIntoSlot(att.id, role));
        actions.append(btn);
      }
      li.append(actions);
    }
    listEl.append(li);
  }

  if (supported.length === 0) {
    statusEl.textContent = 'No .docx or .pdf attachments found on this email. Choose or drop files from your computer below.';
    return;
  }

  if (supported.length === 1) {
    const single = supported[0]!;
    const ok = await loadOutlookAttachmentIntoSlot(single.id, 'modified');
    if (myRefreshSeq !== outlookRefreshSeq) return;
    if (ok) {
      statusEl.textContent = `Loaded "${single.name}" into Modified. Choose or drop your Original draft from your computer below.`;
    }
    return;
  }

  if (supported.length === 2) {
    const [first, second] = supported as [typeof supported[number], typeof supported[number]];
    statusEl.textContent = `Found 2 supported attachments: "${first.name}" and "${second.name}". Compare them, or choose another draft from your computer below.`;
    compareTwoBtn.hidden = false;
    compareTwoBtn.onclick = async () => {
      if (running || myRefreshSeq !== outlookRefreshSeq) return;
      compareTwoBtn.disabled = true;
      try {
        const ok1 = await loadOutlookAttachmentIntoSlot(first.id, 'original');
        if (!ok1 || running || myRefreshSeq !== outlookRefreshSeq) return;
        const ok2 = await loadOutlookAttachmentIntoSlot(second.id, 'modified');
        if (!ok2 || running || myRefreshSeq !== outlookRefreshSeq) return;
        await runAddinComparison();
      } finally {
        if (myRefreshSeq === outlookRefreshSeq) compareTwoBtn.disabled = false;
      }
    };
    return;
  }

  statusEl.textContent = `Found ${supported.length} supported attachments. Pick one from this email, or choose a file from your computer below.`;
}

function wireEvents(): void {
  for (const role of ['original', 'modified'] as const) {
    const input = el<HTMLInputElement>(`addin-${role}`);
    el(`pick-${role}`).addEventListener('click', () => input.click());
    input.addEventListener('change', () => {
      const file = input.files?.[0];
      if (file) void handleFileInput(role, file);
      input.value = '';
    });

    const wrap = el(`pick-${role}`).closest('.rl-addin-slotwrap') as HTMLElement;
    wrap.addEventListener('dragover', (e) => {
      e.preventDefault();
      wrap.classList.add('over');
    });
    wrap.addEventListener('dragleave', () => wrap.classList.remove('over'));
    wrap.addEventListener('drop', (e) => {
      e.preventDefault();
      wrap.classList.remove('over');
      const file = e.dataTransfer?.files?.[0];
      if (file) void handleFileInput(role, file);
    });
  }

  el('addin-swap').addEventListener('click', () => {
    slotLoadSeq.original++;
    slotLoadSeq.modified++;
    const tmp = slots.original;
    slots.original = slots.modified;
    slots.modified = tmp;
    renderSlot('original');
    renderSlot('modified');
  });

  el('addin-compare').addEventListener('click', () => void runAddinComparison());
  el('compare-cancel').addEventListener('click', () => activeAbort?.abort());

  el('addin-reset').addEventListener('click', () => {
    activeAbort?.abort();
    activeDialog?.close();
    slotLoadSeq.original++;
    slotLoadSeq.modified++;
    outlookRefreshSeq++;
    outlookAttachSeq++;
    scrubAttachSeq++;
    resetOutlookAttachBusy();
    resetScrubAttachBusy();
    el<HTMLButtonElement>('outlook-compare-two').disabled = false;
    slots.original = undefined;
    slots.modified = undefined;
    state = undefined;
    scrubDocxBytes = undefined;
    setError('error-original');
    setError('error-modified');
    setError('flow-error');
    setError('export-status');
    setError('scrub-error');
    setOutlookAttachStatus();
    setScrubAttachStatus();
    setHidden('tracked-notice', true);
    setHidden('scrub-result', true);
    renderSlot('original');
    renderSlot('modified');
    renderResults();
  });

  el('word-refresh').addEventListener('click', () => void refreshActiveWordDoc());
  el('outlook-refresh').addEventListener('click', () => void refreshOutlookAttachments());

  for (const tab of ['summary', 'checks', 'insights'] as const) {
    el(`tab-btn-${tab}`).addEventListener('click', () => switchTab(tab));
  }

  el('open-viewer').addEventListener('click', () => void openViewerDialog());
  el('open-static-in-word').addEventListener('click', async () => {
    if (state?.staticRedline) await host.openDocxInHost(state.staticRedline, 'redline-static.docx');
  });
  el('open-tracked-in-word').addEventListener('click', async () => {
    if (state?.tracked) await host.openDocxInHost(state.tracked, 'redline-tracked.docx');
  });

  el('export-static').addEventListener('click', () => {
    if (state?.staticRedline) browserDownload(state.staticRedline, DOCX_MIME, 'redline-static.docx');
  });
  el('export-tracked').addEventListener('click', () => {
    if (state?.tracked) browserDownload(state.tracked, DOCX_MIME, 'redline-tracked.docx');
  });
  el('export-pdf').addEventListener('click', () => void handleDownloadPdf(false));
  el('export-pdf-changed').addEventListener('click', () => void handleDownloadPdf(true));
  el('export-issues-docx').addEventListener('click', () => void handleExportIssuesList('docx'));
  el('export-issues-csv').addEventListener('click', () => void handleExportIssuesList('csv'));

  el('attach-static-email').addEventListener('click', () => {
    if (state?.staticRedline) void attachVerifiedBytes(state.staticRedline, 'redline-static.docx', 'outlook');
  });
  el('attach-tracked-email').addEventListener('click', () => {
    if (state?.tracked) void attachVerifiedBytes(state.tracked, 'redline-tracked.docx', 'outlook');
  });
  el('attach-pdf-email').addEventListener('click', () => void handleAttachPdf());
  el('attach-issues-docx-email').addEventListener('click', () => void handleAttachIssuesList('docx'));
  el('attach-issues-csv-email').addEventListener('click', () => void handleAttachIssuesList('csv'));

  el('download-check-report').addEventListener('click', () => {
    if (!state) return;
    const text = Object.values(state.reports)
      .filter((r): r is CheckReport => !!r)
      .map((r) => reportAsText(r, { originalName: state!.details.originalName, modifiedName: state!.details.modifiedName, when: new Date() }))
      .join('\n\n---\n\n');
    browserDownload(new TextEncoder().encode(text), TXT_MIME, 'redline-check-report.txt');
  });

  el('copy-insights-digest').addEventListener('click', async () => {
    if (!state?.insights) return;
    const notice = el('insights-copy-status');
    try {
      await navigator.clipboard.writeText(state.insights.digest.fullMarkdown);
      notice.textContent = 'Insights digest copied to clipboard.';
    } catch {
      notice.textContent = 'Could not access clipboard in this host.';
    }
    notice.hidden = false;
  });

  el('scrub-run').addEventListener('click', () => void runActiveDocScrub());
  el<HTMLInputElement>('scrub-file').addEventListener('change', async (e) => {
    const file = (e.currentTarget as HTMLInputElement).files?.[0];
    if (file) {
      const bytes = new Uint8Array(await file.arrayBuffer());
      await runActiveDocScrub({ name: file.name, bytes });
    }
    (e.currentTarget as HTMLInputElement).value = '';
  });
  el('scrub-open-word').addEventListener('click', async () => {
    if (scrubDocxBytes) await host.openDocxInHost(scrubDocxBytes, scrubDocxName);
  });
  el('scrub-attach-email').addEventListener('click', () => {
    if (scrubDocxBytes) void attachVerifiedBytes(scrubDocxBytes, scrubDocxName, 'scrub');
  });
  el('scrub-download').addEventListener('click', () => {
    if (scrubDocxBytes) browserDownload(scrubDocxBytes, DOCX_MIME, scrubDocxName);
  });

  window.addEventListener('beforeunload', () => {
    activeDialog?.close();
    activeAbort?.abort();
    producer.terminate();
    checker.terminate();
    pdfCompareClient?.terminate();
    pdfOcrClient?.terminate();
  });
}

async function init(): Promise<void> {
  wireEvents();
  host = await detectOfficeHost();
  el('host-badge').textContent = host.hostLabel;
  if (host.kind === 'word') {
    setHidden('word-bar', false);
    el('scrub-run').textContent = 'Scrub Active Document';
    await refreshActiveWordDoc();
  } else if (host.kind === 'outlook') {
    setHidden('outlook-bar', false);
    el('scrub-run').textContent = 'Scrub Word Document';
    await refreshOutlookAttachments();
  } else {
    el('scrub-run').textContent = 'Scrub Word Document';
  }
}

void init();
