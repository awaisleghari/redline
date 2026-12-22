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

/** The parts of the redline on the screen that each block was read from (two, where a paragraph runs over a page). */
const drawnAs = new WeakMap<IntelBlock, HTMLElement[]>();

/** Where a finding stands on the screen: its change, or else its own paragraph. Nothing is guessed from its words. */
export function placeOf(viewerRoot: ParentNode, doc: LegalInsightsDoc, target: JumpTarget): HTMLElement | undefined {
  if (target.stopId !== undefined) {
    const mark = viewerRoot.querySelector<HTMLElement>(`[data-chg="${target.stopId}"]`);
    if (mark) return mark;
  }
  const block = doc.blocks[target.blockIndex];
  const parts = (block && drawnAs.get(block)) ?? [];
  const words = target.highlightText?.toLowerCase();
  return parts.find((part) => words && (part.textContent ?? '').toLowerCase().includes(words)) ?? parts[0];
}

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
  // The viewer draws every Word paragraph as <p>, with the name of its style in a class.
  if (/^h[1-6]$/.test(tag) || Array.from(el.classList).some((name) => /^docx-heading/i.test(name))) return 'heading';
  if (Array.from(el.classList).some((name) => /^docx-TOC\d/i.test(name))) return 'contents';
  if (tag === 'tr') return 'table_row';
  if (el.closest('.page-header, .page-footer, [data-hf-type]')) return 'running';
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
  // Inside a number that Word counts itself.
  let counted = false;
  const pushText = (text: string, curOp: IntelOp, curStopId: number | undefined, isOldNumber: boolean): void => {
    if (!text) return;
    const prev = spans[spans.length - 1];
    if (prev && prev.op === curOp && prev.stopId === curStopId && !!prev.isOldNumber === isOldNumber && !!prev.isAutoNumber === counted) {
      prev.text += text;
    } else {
      spans.push({ op: curOp, text, stopId: curStopId, page, isOldNumber: isOldNumber || undefined, isAutoNumber: counted || undefined });
    }
  };
  const walk = (node: Node, curOp: IntelOp, curStopId: number | undefined, isOldNumber: boolean): void => {
    if (node.nodeType === 3) {
      pushText(node.nodeValue ?? '', curOp, curStopId, isOldNumber);
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as Element;
    if (el.getAttribute('data-legend') !== null) return;
    const cls = el.className || '';
    // Skip synthetic paragraph-break notes so they don't pollute clause text.
    if (typeof cls === 'string' && cls.includes('docx-RedlineParagraphSign')) return;

    // The mark of a footnote is no part of the number before it: "clause 20.1" and note 30 are not clause 20.130.
    if (typeof cls === 'string' && /\b(?:foot|end)note-ref\b/.test(cls)) return;

    const tag = (el.localName || el.tagName).toLowerCase();
    // A tab is an empty box on the page. Without it "Schedule 2" and its page 16 are read as Schedule 216.
    if (tag === 'br' || el.getAttribute('data-docx-tab') !== null) {
      pushText(' ', curOp, curStopId, isOldNumber);
      if (tag === 'br' || !el.childNodes.length) return;
    }

    const nextOldNum = isOldNumber || (typeof cls === 'string' && cls.includes('docx-RedlineOldNumber'));
    const nextOp = markOpOf(el) ?? curOp;
    const chgAttr = el.getAttribute('data-chg');
    const parsedChg = chgAttr ? parseInt(chgAttr, 10) : NaN;
    const nextStop = Number.isFinite(parsedChg) && parsedChg > 0 ? parsedChg : curStopId;

    const marker = !counted && el.getAttribute('data-list-marker') !== null && !nextOldNum;
    if (marker) counted = true;
    let seenCell = false;
    let seenBlockChild = false;
    for (let i = 0; i < el.childNodes.length; i++) {
      const child = el.childNodes[i]!;
      if (child.nodeType === 1) {
        const cTag = ((child as Element).localName || (child as Element).tagName).toLowerCase();
        if (cTag === 'td' || cTag === 'th') {
          if (seenCell) pushText(' | ', 'equal', undefined, false);
          seenCell = true;
        } else if (cTag === 'p' || cTag === 'div' || cTag === 'li') {
          if (seenBlockChild) pushText(' ', 'equal', undefined, false);
          seenBlockChild = true;
        }
      }
      walk(child, nextOp, nextStop, nextOldNum);
    }
    // A number that Word counts itself stands apart from its clause on the page, but not in the text: "2.1The Customer".
    const last = spans[spans.length - 1];
    if (marker) counted = false;
    if (el.getAttribute('data-list-marker') && !el.parentElement?.closest('[data-list-marker]') && last && !/\s$/.test(last.text)) last.text += ' ';
  };

  let seenCell = false;
  for (let i = 0; i < blockEl.childNodes.length; i++) {
    const child = blockEl.childNodes[i]!;
    if (child.nodeType === 1) {
      const cTag = ((child as Element).localName || (child as Element).tagName).toLowerCase();
      if (cTag === 'td' || cTag === 'th') {
        if (seenCell) pushText(' | ', 'equal', undefined, false);
        seenCell = true;
      }
    }
    walk(child, 'equal', undefined, false);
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
      if (el.classList.contains('rl-fn-title')) continue;
      // Avoid double-extracting nested blocks inside <tr>, <li>, or <blockquote>.
      const containerAncestor = el.parentElement?.closest('tr, li, blockquote');
      if (containerAncestor && containerAncestor !== el) continue;
      if (!(el.textContent ?? '').trim()) continue;

      // Deduplicate repeated running headers/footers across pages (preserving distinct marked changes).
      const running = el.closest('.page-header, .page-footer, [data-hf-type]');
      if (running) {
        const marks = Array.from(running.querySelectorAll('.rl-ins, .rl-del, .rl-mvf, .rl-mvt'))
          .map((m) => `${m.className}:${m.textContent ?? ''}`)
          .join('|');
        const kind = running.classList.contains('page-footer') ? 'footer' : 'header';
        const key = `${kind}|${(el.textContent ?? '').replace(/\s+/g, ' ').trim()}|${marks}`;
        if (seenHeaders.has(key)) continue;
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
  const blocks: IntelBlock[] = [];
  const byAnchor = new Map<string, IntelBlock>();

  for (const { el, page } of collectEligibleBlocks(viewerRoot)) {
    const spans = collectSpansFromBlock(el, page);
    if (spans.length === 0 || !spans.some((s) => s.text.trim().length > 0)) continue;
    const kind = blockKindOf(el);
    // A paragraph that runs over the foot of a page is drawn in two parts, and is one paragraph.
    const anchor = kind === 'running' || kind === 'table_row' ? '' : (el.getAttribute('data-source-anchor-id') ?? '');
    const begun = anchor && Number(el.getAttribute('data-fragment-index')) > 0 ? byAnchor.get(anchor) : undefined;
    if (begun) {
      const last = begun.spans[begun.spans.length - 1];
      if (last && !/\s$/.test(last.text) && !/^\s/.test(spans[0]!.text)) last.text += ' ';
      begun.spans.push(...spans);
      drawnAs.get(begun)!.push(el as HTMLElement);
      continue;
    }
    const block: IntelBlock = { index: blocks.length, kind, page, spans, look: el.getAttribute('class') ?? undefined };
    if ([...el.querySelectorAll('.docx-RedlineParagraphSign')].some((sign) => /break added/.test(sign.textContent ?? ''))) block.breakAdded = true;
    blocks.push(block);
    drawnAs.set(block, [el as HTMLElement]);
    if (anchor) byAnchor.set(anchor, block);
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

  const doc = fromPdfCompareOutput(diff, {
    stopPageMap,
    wordFieldRefs,
    meta: opts.meta,
  });
  if (opts.viewerRoot) {
    const drawn = new Map(Array.from(opts.viewerRoot.querySelectorAll<HTMLElement>('[data-block]')).map((el) => [el.getAttribute('data-block'), el]));
    for (const block of doc.blocks) {
      const el = drawn.get(block.sourceBlock ?? '');
      if (el) drawnAs.set(block, [el]);
    }
  }
  return doc;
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
