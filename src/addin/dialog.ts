/**
 * Full-width Office Add-In Viewer Dialog (`/addin/dialog#session=<uuid>`).
 *
 * Receives comparison payload strictly over the ephemeral zero-persistence
 * dialog channel (Office `messageParent`/`messageChild` or `BroadcastChannel`),
 * mounts the exact Litera-style viewer (`redline-view.ts` or `pdf-flowing-view.ts`
 * + optional `OriginalPagesView`), adds a clickable Insights jump drawer, and
 * delegates `Open in Word` back to the parent Task Pane.
 */
import { runIssuesListExport } from '../app/issues-list-flow';
import { buildPdfInsightsDoc, buildWordInsightsDoc, findJumpElement } from '../app/legal-insights-adapter';
import { renderFlowingRedlineView } from '../app/pdf-flowing-view';
import { OriginalPagesView } from '../app/pdf-original-view';
import { buildRedline, clear, contentOf, extractViewerSnapshot, fit, layOut, showPages, type PagesView, type RedlineModel } from '../app/redline-view';
import { CheckerClient } from '../checker/checker-client';
import { CompareClient } from '../producer/compare-client';
import {
  analyzeLegalInsights,
  buildIssuesList,
  buildIssuesListCsvBytes,
  buildIssuesListDocx,
  type JumpTarget,
  type LegalInsightsDoc,
  type LegalInsightsReport,
} from '../producer/legal-intel';
import {
  createDialogTransport,
  DialogChunkAssembler,
  parseDialogEnvelope,
  parseDialogSessionFromHash,
  type DialogChildTransport,
  type DialogViewerPayload,
} from './dialog-channel';
import { browserDownload } from './office-bridge';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PDF_MIME = 'application/pdf';
const CSV_MIME = 'text/csv;charset=utf-8';
const ZOOM_STEPS = [0.5, 0.75, 0.9, 1, 1.15, 1.3, 1.5, 1.75, 2.0];

function el<T extends HTMLElement>(id: string): T {
  const node = document.getElementById(id);
  if (!node) throw new Error(`Missing element #${id}`);
  return node as T;
}

const setHidden = (id: string, hidden: boolean): void => void document.getElementById(id)?.toggleAttribute('hidden', hidden);

let transport: DialogChildTransport | undefined;
let sessionId: string | undefined;
let payload: DialogViewerPayload | undefined;
let pagesView: PagesView | undefined;
let originalView: OriginalPagesView | undefined;
let insightsDoc: LegalInsightsDoc | undefined;
let insights: LegalInsightsReport | undefined;
let checker: CheckerClient | undefined;
let pagesShown: 'all' | 'changed' = 'all';
let viewMode: 'flowing' | 'original' = 'flowing';
let userZoom = 1;
let stopCount = 0;
let stopIndex = 0;
let highlightTimer: number | undefined;

function showStatus(msg: string, autoHideMs = 0): void {
  const bar = el('dialog-status');
  bar.textContent = msg;
  bar.hidden = !msg;
  if (autoHideMs > 0) {
    window.setTimeout(() => {
      if (bar.textContent === msg) bar.hidden = true;
    }, autoHideMs);
  }
}

function getStopElements(): HTMLElement[] {
  const docEl = el('dialog-doc');
  return Array.from(contentOf(docEl).querySelectorAll<HTMLElement>('[data-chg]'));
}

function updateCounter(): void {
  el('dlg-counter').textContent = stopCount > 0 ? `${stopIndex} / ${stopCount}` : '0 / 0';
}

function jumpToElement(target: HTMLElement | null): void {
  if (!target) return;
  target.scrollIntoView({ behavior: 'smooth', block: 'center' });
  target.classList.add('rl-dialog-highlight');
  if (highlightTimer !== undefined) window.clearTimeout(highlightTimer);
  highlightTimer = window.setTimeout(() => target.classList.remove('rl-dialog-highlight'), 1800);
}

function stepChange(delta: -1 | 1): void {
  if (stopCount === 0) return;
  const stops = getStopElements();
  if (stops.length === 0) return;
  stopIndex = stopIndex === 0 ? 1 : ((stopIndex - 1 + delta + stopCount) % stopCount) + 1;
  updateCounter();
  const target = stops.find((node) => Number(node.getAttribute('data-chg')) === stopIndex) ?? stops[0] ?? null;
  jumpToElement(target);
}

function applyZoom(): void {
  el('dlg-zoom-reset').textContent = `${Math.round(userZoom * 100)}%`;
  el<HTMLButtonElement>('dlg-zoom-out').disabled = userZoom <= ZOOM_STEPS[0]! + 0.001;
  el<HTMLButtonElement>('dlg-zoom-in').disabled = userZoom >= ZOOM_STEPS[ZOOM_STEPS.length - 1]! - 0.001;
  fit(el('dialog-doc'), userZoom);
  originalView?.setZoom(userZoom);
}

function stepZoom(dir: -1 | 1): void {
  const idx = ZOOM_STEPS.findIndex((s) => Math.abs(s - userZoom) < 0.02);
  let next = userZoom;
  if (idx >= 0) next = ZOOM_STEPS[Math.max(0, Math.min(ZOOM_STEPS.length - 1, idx + dir))]!;
  else next = dir > 0 ? ZOOM_STEPS[ZOOM_STEPS.length - 1]! : ZOOM_STEPS[0]!;
  userZoom = next;
  applyZoom();
}

function renderInsightsDrawer(report: LegalInsightsReport): void {
  const container = el('dlg-insights-content');
  container.replaceChildren();

  const appendSection = (heading: string, rows: Array<{ label: string; sub: string; jump: JumpTarget }>) => {
    const group = document.createElement('div');
    group.className = 'rl-addin-insight-group';
    const h = document.createElement('h3');
    h.className = 'rl-addin-subhead';
    h.textContent = `${heading} (${rows.length})`;
    group.append(h);

    if (rows.length === 0) {
      const p = document.createElement('p');
      p.className = 'rl-addin-micro';
      p.textContent = 'None detected.';
      group.append(p);
    } else {
      for (const row of rows) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'rl-btn rl-dialog-insight-item';
        const t = document.createElement('span');
        t.textContent = row.label;
        const s = document.createElement('span');
        s.className = 'rl-addin-micro';
        s.textContent = row.sub;
        btn.append(t, s);
        btn.addEventListener('click', () => {
          const target = findJumpElement(contentOf(el('dialog-doc')), row.jump);
          jumpToElement(target);
        });
        group.append(btn);
      }
    }
    container.append(group);
  };

  appendSection(
    'Figures & Dates',
    report.figures.map((f) => ({
      label: `${f.before ?? '—'} → ${f.after ?? '—'}`,
      sub: `Page ${f.jump.page}${f.clauseLabel ? ` · ${f.clauseLabel}` : ''}`,
      jump: f.jump,
    })),
  );
  appendSection(
    'Defined-Term Ripples',
    report.definedTerms.map((t) => ({
      label: `"${t.term}"`,
      sub: `${t.usageCount} downstream use(s) · p. ${t.definitionJump.page}`,
      jump: t.definitionJump,
    })),
  );
  appendSection(
    'Cross-References',
    report.crossRefs.map((c) => ({
      label: c.referenceText,
      sub: `${c.reason} · p. ${c.jump.page}`,
      jump: c.jump,
    })),
  );
}

async function mountPayload(data: DialogViewerPayload): Promise<void> {
  payload = data;
  setHidden('dialog-empty', true);
  setHidden('dialog-controls', false);
  el('dialog-title').textContent = `${data.originalName} → ${data.modifiedName}`;
  document.title = `${data.originalName} → ${data.modifiedName} — redline`;

  setHidden('dlg-open-word', data.hostKind !== 'word' || (!data.staticRedlineDocx && !data.trackedChangesDocx));
  setHidden('dlg-exp-static', !data.staticRedlineDocx);
  setHidden('dlg-exp-tracked', !data.trackedChangesDocx);
  setHidden('dlg-exp-pdf', !data.pdfCompare?.flowingPdf);
  setHidden('dlg-exp-issues-docx', !data.staticRedlineDocx);
  setHidden('dlg-exp-issues-csv', !data.staticRedlineDocx);

  const docEl = el('dialog-doc');
  clear(docEl);
  stopIndex = 0;

  if (data.pairKind === 'docx-docx' && data.staticRedlineHtml) {
    const rustHtml = data.staticRedlineHtml;
    const drawAndBind = async (html: string): Promise<{ model: RedlineModel; pages: PagesView }> => {
      const m = buildRedline(html);
      const pv = await layOut(docEl, m);
      pagesView = pv;
      stopCount = m.stops;
      showPages(docEl, pv, pagesShown);
      applyZoom();
      updateCounter();
      return { model: m, pages: pv };
    };
    const safeCheckViewer = async (staticDocx: Uint8Array): Promise<{ passed: boolean; crashed: boolean }> => {
      try {
        checker ??= new CheckerClient();
        const report = await checker.checkViewerPages({
          staticRedline: staticDocx,
          pages: extractViewerSnapshot(contentOf(docEl)),
        });
        return { passed: report.passed, crashed: false };
      } catch {
        return { passed: false, crashed: true };
      }
    };

    const rustDrawn = await drawAndBind(rustHtml);
    let activeEngine: 'rust' | 'docxodus' = 'rust';
    if (data.staticRedlineDocx) {
      let check = await safeCheckViewer(data.staticRedlineDocx);
      if (!check.passed && !check.crashed) {
        let touchedDom = false;
        try {
          const fallbackClient = new CompareClient();
          try {
            const fallbackHtml = await fallbackClient.renderHtml(data.staticRedlineDocx, 'docxodus');
            touchedDom = true;
            await drawAndBind(fallbackHtml);
            activeEngine = 'docxodus';
            check = await safeCheckViewer(data.staticRedlineDocx);
          } finally {
            fallbackClient.terminate();
          }
        } catch {
          activeEngine = 'rust';
          if (touchedDom) {
            try {
              await drawAndBind(rustHtml);
            } catch {
              pagesView = rustDrawn.pages;
              stopCount = rustDrawn.model.stops;
              updateCounter();
            }
          }
          check = { passed: false, crashed: false };
        }
      }
      docEl.dataset.viewerEngine = activeEngine;
      docEl.dataset.viewerChecked = check.passed ? 'passed' : 'warn';
      if (!check.passed) {
        el('dialog-banner').textContent = 'Some words or clause numbers on screen may differ from the Word file. The downloaded Word files passed every check.';
        setHidden('dialog-banner', false);
      } else {
        setHidden('dialog-banner', true);
      }
    }

    insightsDoc = await buildWordInsightsDoc(contentOf(docEl), {
      modifiedDocxBytes: data.modifiedDocxBytes,
      meta: { originalName: data.originalName, modifiedName: data.modifiedName, comparedAt: data.comparedAt },
    });
    insights = analyzeLegalInsights(insightsDoc);
    renderInsightsDrawer(insights);
  } else if (data.pdfCompare) {
    const pc = data.pdfCompare;
    if (pc.bannerText) {
      el('dialog-banner').textContent = pc.bannerText;
      setHidden('dialog-banner', false);
    }
    const flowing = await renderFlowingRedlineView(docEl, pc.diff, {
      originalName: data.originalName,
      modifiedName: data.modifiedName,
      comparedAt: data.comparedAt,
      trackedChangesIn: data.trackedChangesIn,
      visualChangeCount: pc.visualBoxes.length,
      targetSide: pc.targetSide,
    });
    pagesView = flowing.pages;
    stopCount = flowing.stops;
    showPages(docEl, pagesView, pagesShown);
    applyZoom();
    updateCounter();

    if (pc.ocrPageCount > 0 && (pc.originalPdf || pc.modifiedPdf)) {
      setHidden('dialog-mode-switch', false);
      originalView = new OriginalPagesView({
        host: el('dialog-original-host'),
        scrollContainer: el('dialog-viewer'),
        pairKind: data.pairKind === 'pdf-pdf' ? 'pdf-pdf' : 'word-pdf',
        targetSide: pc.targetSide,
        originalPdf: pc.originalPdf,
        modifiedPdf: pc.modifiedPdf,
        diff: pc.diff,
        visualBoxes: pc.visualBoxes,
        pagesShown,
        zoom: userZoom,
      });
    }

    insightsDoc = await buildPdfInsightsDoc(pc.diff, {
      viewerRoot: contentOf(docEl),
      modifiedDocxBytes: data.modifiedDocxBytes,
      meta: { originalName: data.originalName, modifiedName: data.modifiedName, comparedAt: data.comparedAt },
    });
    insights = analyzeLegalInsights(insightsDoc);
    renderInsightsDrawer(insights);
  }
}

async function exportIssuesList(format: 'docx' | 'csv'): Promise<void> {
  if (!payload?.staticRedlineDocx || !insightsDoc || !insights) return;
  showStatus(`Building and checking Issues List (.${format})…`);
  try {
    checker ??= new CheckerClient();
    const summary = buildIssuesList(insightsDoc, insights, {
      filter: 'all',
      meta: { originalName: payload.originalName, modifiedName: payload.modifiedName, comparedAt: payload.comparedAt },
    });
    const result = await runIssuesListExport(
      {
        staticRedlineDocx: payload.staticRedlineDocx,
        originalName: payload.originalName,
        modifiedName: payload.modifiedName,
        format,
        summary,
      },
      {
        buildDocx: (s) => buildIssuesListDocx(s),
        buildCsv: (s) => buildIssuesListCsvBytes(s),
        checkIssuesList: (input) => checker!.checkIssuesList(input),
      },
    );
    if (format === 'docx' && result.docx) {
      browserDownload(result.docx, DOCX_MIME, 'redline-issues-list.docx');
      showStatus('Issues List (.docx) downloaded.', 2500);
    } else if (format === 'csv' && result.csv) {
      browserDownload(result.csv, CSV_MIME, 'redline-issues-list.csv');
      showStatus('Issues List (.csv) downloaded.', 2500);
    } else {
      showStatus('Issues List withheld by the independent Checker.');
    }
  } catch (error) {
    showStatus(error instanceof Error ? `Issues List failed: ${error.message}` : 'Issues List export failed.');
  }
}

function wireControls(): void {
  el('dlg-pages-all').addEventListener('click', () => {
    pagesShown = 'all';
    el('dlg-pages-all').setAttribute('aria-pressed', 'true');
    el('dlg-pages-changed').setAttribute('aria-pressed', 'false');
    if (pagesView) showPages(el('dialog-doc'), pagesView, 'all');
    originalView?.setPagesShown('all');
  });
  el('dlg-pages-changed').addEventListener('click', () => {
    pagesShown = 'changed';
    el('dlg-pages-all').setAttribute('aria-pressed', 'false');
    el('dlg-pages-changed').setAttribute('aria-pressed', 'true');
    if (pagesView) showPages(el('dialog-doc'), pagesView, 'changed');
    originalView?.setPagesShown('changed');
  });

  el('dlg-view-flowing').addEventListener('click', () => {
    viewMode = 'flowing';
    el('dlg-view-flowing').setAttribute('aria-pressed', 'true');
    el('dlg-view-original').setAttribute('aria-pressed', 'false');
    setHidden('dialog-doc', false);
    setHidden('dialog-original-host', true);
  });
  el('dlg-view-original').addEventListener('click', () => {
    if (viewMode === 'original' || !originalView) return;
    viewMode = 'original';
    el('dlg-view-flowing').setAttribute('aria-pressed', 'false');
    el('dlg-view-original').setAttribute('aria-pressed', 'true');
    setHidden('dialog-doc', true);
    setHidden('dialog-original-host', false);
  });

  el('dlg-page-light').addEventListener('click', () => {
    el('dialog-viewer').classList.remove('paper-dark');
    el('dlg-page-light').setAttribute('aria-pressed', 'true');
    el('dlg-page-dark').setAttribute('aria-pressed', 'false');
  });
  el('dlg-page-dark').addEventListener('click', () => {
    el('dialog-viewer').classList.add('paper-dark');
    el('dlg-page-light').setAttribute('aria-pressed', 'false');
    el('dlg-page-dark').setAttribute('aria-pressed', 'true');
  });

  el('dlg-zoom-out').addEventListener('click', () => stepZoom(-1));
  el('dlg-zoom-in').addEventListener('click', () => stepZoom(1));
  el('dlg-zoom-reset').addEventListener('click', () => {
    userZoom = 1;
    applyZoom();
  });

  el('dlg-prev').addEventListener('click', () => stepChange(-1));
  el('dlg-next').addEventListener('click', () => stepChange(1));

  el('dlg-insights-toggle').addEventListener('click', () => {
    const drawer = el('dlg-insights-drawer');
    const open = drawer.hidden;
    drawer.hidden = !open;
    el('dlg-insights-toggle').setAttribute('aria-expanded', String(open));
  });
  el('dlg-insights-close').addEventListener('click', () => {
    setHidden('dlg-insights-drawer', true);
    el('dlg-insights-toggle').setAttribute('aria-expanded', 'false');
  });

  el('dlg-open-word').addEventListener('click', () => {
    if (!transport || !sessionId) return;
    showStatus('Opening redline in Microsoft Word…');
    transport.send({ type: 'open-in-word', sessionId, format: 'static' });
  });

  el('dlg-export-toggle').addEventListener('click', () => {
    const menu = el('dlg-export-menu');
    const open = menu.hidden;
    menu.hidden = !open;
    el('dlg-export-toggle').setAttribute('aria-expanded', String(open));
  });
  el('dlg-exp-static').addEventListener('click', () => {
    setHidden('dlg-export-menu', true);
    if (payload?.staticRedlineDocx) browserDownload(payload.staticRedlineDocx, DOCX_MIME, 'redline-static.docx');
  });
  el('dlg-exp-tracked').addEventListener('click', () => {
    setHidden('dlg-export-menu', true);
    if (payload?.trackedChangesDocx) browserDownload(payload.trackedChangesDocx, DOCX_MIME, 'redline-tracked.docx');
  });
  el('dlg-exp-pdf').addEventListener('click', () => {
    setHidden('dlg-export-menu', true);
    if (payload?.pdfCompare?.flowingPdf) browserDownload(payload.pdfCompare.flowingPdf, PDF_MIME, 'redline-flowing.pdf');
  });
  el('dlg-exp-issues-docx').addEventListener('click', () => {
    setHidden('dlg-export-menu', true);
    void exportIssuesList('docx');
  });
  el('dlg-exp-issues-csv').addEventListener('click', () => {
    setHidden('dlg-export-menu', true);
    void exportIssuesList('csv');
  });
}

async function init(): Promise<void> {
  wireControls();
  sessionId = parseDialogSessionFromHash(window.location.hash);
  if (!sessionId) {
    el('dialog-title').textContent = 'Missing viewer session';
    el('dialog-empty').textContent = 'Open this viewer from the Redline task pane.';
    return;
  }

  transport = await createDialogTransport(sessionId);
  const assembler = new DialogChunkAssembler(sessionId);

  transport.onMessage((raw) => {
    const env = parseDialogEnvelope(raw);
    if (!env || env.sessionId !== sessionId) return;
    if (env.type === 'chunk') {
      let assembled: DialogViewerPayload | undefined;
      try {
        assembled = assembler.accept(raw);
      } catch (error) {
        assembler.clear();
        el('dialog-title').textContent = 'Could not load redline';
        el('dialog-empty').textContent =
          error instanceof Error ? `Failed to read comparison data: ${error.message}` : 'Failed to read comparison data.';
        setHidden('dialog-empty', false);
        showStatus('Viewer could not decode the comparison payload.');
        return;
      }
      if (assembled) {
        transport?.send({ type: 'ack', sessionId: sessionId! });
        void mountPayload(assembled);
      }
    } else if (env.type === 'open-in-word-result') {
      if (env.outcome === 'opened-in-word') {
        showStatus('Opened in Microsoft Word.', 3000);
      } else if (env.outcome === 'downloaded') {
        showStatus('Word direct open was unavailable — downloaded .docx instead.', 4000);
      } else {
        showStatus(env.message || 'Could not open document in Word.');
      }
    }
  });

  window.addEventListener('beforeunload', () => {
    assembler.clear();
    payload = undefined;
    insightsDoc = undefined;
    insights = undefined;
    originalView?.destroy();
    checker?.terminate();
    transport?.close();
  });

  transport.send({ type: 'ready', sessionId });
}

void init();
