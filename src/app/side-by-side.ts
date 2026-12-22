/**
 * The page a change is on, twice: on the left with the words that were, on the right with the words that are.
 * Both are copies of the redline's own page, each with the other side's marks left out. Nothing is compared again.
 */
import { contentOf } from './redline-view';

const SIDE_CSS = `
:host { all: initial; display: block; }
.page-box { position: relative; margin: 0 !important; border-radius: 3px; box-shadow: none !important; }
.rl-pagelabel, .rl-gap { display: none; }
.is-was :is(.rl-ins, .rl-mvt):not([data-legend]), .is-now :is(.rl-del, .rl-mvf):not([data-legend]) { display: none !important; }
:is(.rl-ins, .rl-del, .rl-mvf, .rl-mvt):not([data-legend]) { text-decoration: none !important; border-radius: 2px; }
.rl-ins:not([data-legend]) { background-color: rgb(47 85 200 / .14) !important; }
.rl-del:not([data-legend]) { background-color: rgb(176 52 74 / .14) !important; }
:is(.rl-mvf, .rl-mvt):not([data-legend]) { background-color: rgb(28 110 84 / .14) !important; }
[data-chg] { cursor: auto !important; }
[data-here] { box-shadow: 0 0 0 2px currentColor; }
`;

export function showSides(doc: HTMLElement, hosts: { was: HTMLElement; now: HTMLElement }, page: number, change: number): void {
  const root = contentOf(doc);
  const box = root.querySelector<HTMLElement>(`.page-box[data-page="${page}"]`);
  const rules = Array.from(root.querySelectorAll('style')).map((style) => style.textContent ?? '');
  for (const side of ['was', 'now'] as const) {
    const host = hosts[side];
    const shadow = host.shadowRoot ?? host.attachShadow({ mode: 'open' });
    const own = document.createElement('style');
    own.textContent = `${rules.join('\n')}\n${SIDE_CSS}`;
    shadow.replaceChildren(own);
    if (!box) continue;
    // The document's rules expect the wrapper elements the page stands in.
    const wrap = box.closest('.rl-docroot')?.cloneNode(false) as HTMLElement | undefined;
    const outer = wrap ?? document.createElement('div');
    outer.classList.add(`is-${side}`);
    const copy = box.cloneNode(true) as HTMLElement;
    copy.hidden = false;
    for (const ring of Array.from(copy.querySelectorAll('.rl-cur'))) ring.classList.remove('rl-cur');
    for (const part of Array.from(copy.querySelectorAll('[data-chg][title]'))) part.removeAttribute('title');
    outer.append(copy);
    shadow.append(outer);
    copy.style.zoom = '1';
    const width = copy.offsetWidth;
    copy.style.zoom = String(Math.min(1.25, host.clientWidth / Math.max(1, width)));
    for (const part of Array.from(copy.querySelectorAll<HTMLElement>(`[data-chg="${change}"]`))) part.setAttribute('data-here', '');
  }
}
export function clearSides(hosts: { was: HTMLElement; now: HTMLElement }): void {
  for (const host of [hosts.was, hosts.now]) host.shadowRoot?.replaceChildren();
}
