/**
 * Thin browser-DOM adapter connecting Redline's rendered viewer shadow root
 * (`contentOf(doc)`) to the pure Legal Insights engine in `src/producer/legal-intel/`.
 *
 * App-layer helper intended for Claude's Insights UI tab (see
 * `docs/superpowers/specs/2026-12-21-pillar1-legal-insights-design.md`).
 * Contains no UI markup or styling.
 */
import { extractWordFieldRefs, fromPdfCompareOutput } from '../producer/legal-intel';
import type {
  IntelBlock,
  IntelBlockKind,
  IntelOp,
  IntelSpan,
  JumpTarget,
  LegalInsightsDoc,
} from '../producer/legal-intel/types';
import type { PdfCompareOutput } from '../producer/pdf-protocol';

const BLOCK_SELECTOR = 'p, h1, h2, h3, h4, h5, h6, li, tr, blockquote';

function markOpOf(el: Element): IntelOp | undefined {
  if (el.classList.contains('rl-ins')) return 'insert';
  if (el.classList.contains('rl-del')) return 'delete';
  if (el.classList.contains('rl-mvf')) return 'move_from';
  if (el.classList.contains('rl-mvt')) return 'move_to';
  return undefined;
}

function blockKindOf(el: Element): IntelBlockKind {
  const tag = (el.localName || el.tagName).toLowerCase();
  if (/^h[1-6]$/.test(tag)) return 'heading';
  if (tag === 'tr') return 'table_row';
  if (el.closest('[data-footnote-id]') || el.classList.contains('rl-fn-p')) return 'footnote';
  return 'paragraph';
}

function pageNumberOf(pageBox: Element): number {
  const raw = pageBox.getAttribute('data-page');
  const parsed = raw ? parseInt(raw, 10) : NaN;
  return Number.isFinite(parsed) && parsed > 0 ? parsed : 1;
}

function collectSpansFromBlock(blockEl: Element, page: number): IntelSpan[] {
  const spans: IntelSpan[] = [];
  const walk = (node: Node, curOp: IntelOp, curStopId: number | undefined, isOldNumber: boolean): void => {
    if (node.nodeType === 3) {
      const text = node.nodeValue ?? '';
      if (!text) return;
      const prev = spans[spans.length - 1];
      if (prev && prev.op === curOp && prev.stopId === curStopId && !!prev.isOldNumber === isOldNumber) {
        prev.text += text;
      } else {
        spans.push({
          op: curOp,
          text,
          stopId: curStopId,
          page,
          isOldNumber: isOldNumber || undefined,
        });
      }
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as Element;
    if (el.getAttribute('data-legend') !== null) return;
    const cls = el.className || '';
    // Skip synthetic paragraph-break notes so they don't pollute clause text.
    if (typeof cls === 'string' && cls.includes('docx-RedlineParagraphSign')) return;

    const nextOldNum = isOldNumber || (typeof cls === 'string' && cls.includes('docx-RedlineOldNumber'));
    const nextOp = markOpOf(el) ?? curOp;
    const chgAttr = el.getAttribute('data-chg');
    const parsedChg = chgAttr ? parseInt(chgAttr, 10) : NaN;
    const nextStop = Number.isFinite(parsedChg) && parsedChg > 0 ? parsedChg : curStopId;

    for (let i = 0; i < el.childNodes.length; i++) {
      walk(el.childNodes[i]!, nextOp, nextStop, nextOldNum);
    }
  };

  for (let i = 0; i < blockEl.childNodes.length; i++) {
    walk(blockEl.childNodes[i]!, 'equal', undefined, false);
  }
  return spans;
}

function collectEligibleBlocks(viewerRoot: ParentNode): Array<{ el: Element; page: number }> {
  const results: Array<{ el: Element; page: number }> = [];
  const pageBoxes = Array.from(viewerRoot.querySelectorAll('.page-box'));
  const seenHeaders = new Set<string>();

  for (const box of pageBoxes) {
    if (box.classList.contains('rl-cover')) continue;
    const page = pageNumberOf(box);
    const candidates = Array.from(box.querySelectorAll(BLOCK_SELECTOR));

    for (const el of candidates) {
      if (el.closest('.rl-cover')) continue;
      if (el.closest('[data-legend]')) continue;
      // Avoid double-extracting <p> inside <tr> (handled at table row level).
      const tag = (el.localName || el.tagName).toLowerCase();
      if (tag !== 'tr' && el.closest('tr') && el.closest('tr') !== el) continue;

      // Deduplicate repeated running headers/footers across pages.
      const running = el.closest('.page-header, .page-footer, [data-hf-type]');
      if (running) {
        const key = (el.textContent ?? '').replace(/\d+/g, '#').trim();
        if (!key || seenHeaders.has(key)) continue;
        seenHeaders.add(key);
      }

      results.push({ el, page });
    }
  }
  return results;
}

export interface WordInsightsOptions {
  /** Optional modified `.docx` bytes to enable Word REF/NOTEREF field-error auditing. */
  modifiedDocxBytes?: Uint8Array;
  meta?: LegalInsightsDoc['meta'];
}

/**
 * Extract a `LegalInsightsDoc` directly from the laid-out Word↔Word redline
 * viewer shadow root (`contentOf(doc)`), guaranteeing exact page numbers and
 * exact `[data-chg]` stop IDs for click-to-jump navigation.
 */
export async function buildWordInsightsDoc(
  viewerRoot: ParentNode,
  opts: WordInsightsOptions = {},
): Promise<LegalInsightsDoc> {
  const eligible = collectEligibleBlocks(viewerRoot);
  const blocks: IntelBlock[] = [];

  for (const { el, page } of eligible) {
    const spans = collectSpansFromBlock(el, page);
    if (spans.length === 0 || !spans.some((s) => s.text.trim().length > 0)) continue;
    blocks.push({
      index: blocks.length,
      kind: blockKindOf(el),
      page,
      spans,
    });
  }

  const wordFieldRefs = opts.modifiedDocxBytes
    ? await extractWordFieldRefs(opts.modifiedDocxBytes)
    : undefined;

  return {
    blocks,
    wordFieldRefs,
    meta: opts.meta,
  };
}

export interface PdfInsightsOptions {
  /** Optional flowing viewer shadow root (`contentOf(doc)`) to map stopIds to exact viewer pages. */
  viewerRoot?: ParentNode;
  /** Optional modified `.docx` bytes (for Word↔PDF when modified is `.docx`). */
  modifiedDocxBytes?: Uint8Array;
  meta?: LegalInsightsDoc['meta'];
}

function buildStopPageMap(viewerRoot: ParentNode): Map<number, number> {
  const map = new Map<number, number>();
  const nodes = Array.from(viewerRoot.querySelectorAll('[data-chg]'));
  for (const el of nodes) {
    const raw = el.getAttribute('data-chg');
    const stopId = raw ? parseInt(raw, 10) : NaN;
    if (!Number.isFinite(stopId) || stopId <= 0 || map.has(stopId)) continue;
    const box = el.closest('.page-box');
    if (box) {
      map.set(stopId, pageNumberOf(box));
    }
  }
  return map;
}

/**
 * Build a `LegalInsightsDoc` for PDF↔PDF or Word↔PDF comparisons.
 */
export async function buildPdfInsightsDoc(
  diff: PdfCompareOutput,
  opts: PdfInsightsOptions = {},
): Promise<LegalInsightsDoc> {
  const stopPageMap = opts.viewerRoot ? buildStopPageMap(opts.viewerRoot) : undefined;
  const wordFieldRefs = opts.modifiedDocxBytes
    ? await extractWordFieldRefs(opts.modifiedDocxBytes)
    : undefined;

  return fromPdfCompareOutput(diff, {
    stopPageMap,
    wordFieldRefs,
    meta: opts.meta,
  });
}

/**
 * Resolve a `JumpTarget` back to the rendered DOM element inside `contentOf(doc)`.
 * Prefers exact `[data-chg="<stopId>"]`, falling back to matching `page` +
 * `highlightText` (or `blockIndex`) so unchanged clauses jump accurately too.
 */
export function findJumpElement(viewerRoot: ParentNode, target: JumpTarget): HTMLElement | null {
  if (target.stopId !== undefined) {
    const byStop = viewerRoot.querySelector(`[data-chg="${target.stopId}"]`);
    if (byStop) return byStop as HTMLElement;
  }

  const eligible = collectEligibleBlocks(viewerRoot);
  const needle = target.highlightText?.trim().toLowerCase();

  if (needle) {
    // Prefer exact page match first.
    for (const { el, page } of eligible) {
      if (page === target.page && (el.textContent ?? '').toLowerCase().includes(needle)) {
        return el as HTMLElement;
      }
    }
    // Fallback to any non-cover block containing the text.
    for (const { el } of eligible) {
      if ((el.textContent ?? '').toLowerCase().includes(needle)) {
        return el as HTMLElement;
      }
    }
  }

  const byIndex = eligible[target.blockIndex]?.el;
  return (byIndex as HTMLElement | undefined) ?? null;
}
