/**
 * Paints the pages of the reader's own redline for the room.
 *
 * The pages are already laid out in the viewer (redline-view.ts). This reads where each word stands on them and draws
 * the same words in the same places on a canvas. It is a picture for finding your way; the Page view shows the document
 * itself, in the colours the downloads have.
 */
import { contentOf, naturalWidth } from './redline-view';

type Kind = 'ins' | 'del' | 'mov' | 'fmt';
/** The marks on paper in the room: the theme's three colours, deep enough to read on a sheet. */
export const PAPER_INK: Record<Kind, string> = { ins: '#2F55C8', del: '#B0344A', mov: '#1C6E54', fmt: '#8A744A' };

export const pageBoxesOf = (doc: HTMLElement): HTMLElement[] => Array.from(contentOf(doc).querySelectorAll<HTMLElement>('.page-box'));

const css = (name: string): string => getComputedStyle(document.documentElement).getPropertyValue(name).trim();

interface Hand { font: (scale: number) => string; ink: string; kind?: Kind; legend: boolean; gone: boolean }

function handOf(element: Element, type: string): Hand {
  const style = getComputedStyle(element);
  const mark = element.closest('.rl-ins, .rl-del, .rl-mvf, .rl-mvt, .rl-fmt');
  const kind: Kind | undefined = !mark ? undefined : mark.classList.contains('rl-ins') ? 'ins' : mark.classList.contains('rl-del') ? 'del' : mark.classList.contains('rl-fmt') ? 'fmt' : 'mov';
  const rgb = /(\d+)[,\s]+(\d+)[,\s]+(\d+)/.exec(style.color);
  const dark = !rgb || Number(rgb[1]) + Number(rgb[2]) + Number(rgb[3]) < 200;
  const size = parseFloat(style.fontSize);
  return {
    font: (scale) => `${style.fontStyle} ${style.fontWeight} ${(size * scale).toFixed(2)}px ${style.fontFamily}`,
    ink: kind && kind !== 'fmt' ? PAPER_INK[kind] : dark ? type : style.color,
    kind,
    legend: !!mark?.closest('[data-legend]'),
    gone: style.visibility === 'collapse' || style.opacity === '0',
  };
}

export function paintPage(canvas: HTMLCanvasElement, box: HTMLElement, width: number, marked: boolean): boolean {
  const frame = box.getBoundingClientRect();
  if (!frame.width) return false;
  const scale = width / frame.width;
  canvas.width = Math.round(width);
  canvas.height = Math.round(frame.height * scale);
  const pen = canvas.getContext('2d')!;
  const type = css('--rl-type') || '#2C2D34';
  pen.fillStyle = css('--rl-sheet') || '#FFFFFF';
  pen.fillRect(0, 0, canvas.width, canvas.height);
  // The page itself is zoomed to fit the viewer; type sizes are given before that zoom.
  const zoom = Number(getComputedStyle(box).getPropertyValue('--rl-zoom')) || 1;
  const typeScale = (frame.width / naturalWidth(box, zoom)) * scale;

  for (const cell of Array.from(box.querySelectorAll<HTMLElement>('td, th'))) {
    const rect = cell.getBoundingClientRect();
    if (!rect.width || parseFloat(getComputedStyle(cell).borderTopWidth) === 0) continue;
    pen.strokeStyle = type;
    pen.globalAlpha = 0.35;
    pen.lineWidth = Math.max(0.5, scale * 0.8);
    pen.strokeRect((rect.left - frame.left) * scale, (rect.top - frame.top) * scale, rect.width * scale, rect.height * scale);
    pen.globalAlpha = 1;
  }
  for (const image of Array.from(box.querySelectorAll('img'))) {
    const rect = image.getBoundingClientRect();
    if (image.complete && image.naturalWidth) pen.drawImage(image, (rect.left - frame.left) * scale, (rect.top - frame.top) * scale, rect.width * scale, rect.height * scale);
  }

  const hands = new Map<Element, Hand>();
  const range = document.createRange();
  const walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT);
  let font = '';
  let ascent = 0;
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const text = node.nodeValue ?? '';
    if (!text.trim() || !node.parentElement) continue;
    let hand = hands.get(node.parentElement);
    if (!hand) hands.set(node.parentElement, (hand = handOf(node.parentElement, type)));
    if (hand.gone) continue;
    // An unlit page shows the wording as it now stands: nothing marked, and no words that are gone.
    if (!marked && hand.kind === 'del' && !hand.legend) continue;
    const want = hand.font(typeScale);
    if (want !== font) {
      pen.font = font = want;
      ascent = pen.measureText('x').fontBoundingBoxAscent;
    }
    for (const word of text.matchAll(/\S+/g)) {
      range.setStart(node, word.index);
      range.setEnd(node, word.index + word[0].length);
      const rect = range.getBoundingClientRect();
      if (!rect.width) continue;
      const x = (rect.left - frame.left) * scale;
      const y = (rect.top - frame.top) * scale;
      const w = rect.width * scale;
      const h = rect.height * scale;
      const kind = marked ? hand.kind : undefined;
      if (kind) {
        pen.fillStyle = PAPER_INK[kind];
        // From across the room a wash of colour is what can be seen. Close up, a page is a redline: lines, no shading.
        if (!hand.legend && (width <= 500 || kind === 'fmt')) {
          pen.globalAlpha = width > 500 ? 0.13 : 0.34;
          pen.fillRect(x - 1, y, w + h * 0.24, h);
          pen.globalAlpha = 1;
        }
        const line = Math.max(0.6, h * 0.05);
        if (kind === 'del') pen.fillRect(x, y + h * 0.56, w, line);
        else if (kind !== 'fmt') {
          pen.fillRect(x, y + h * 0.9, w, line);
          pen.fillRect(x, y + h * 0.9 + line * 2.2, w, line);
        }
      }
      pen.fillStyle = !marked && hand.kind ? type : hand.ink;
      pen.fillText(word[0], x, y + ascent, w + 1);
    }
  }
  return true;
}
