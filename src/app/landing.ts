/**
 * The landing page: one room, walked through by scrolling. How far the reader has scrolled decides what is said and
 * what the room does; nothing plays on its own, and nothing waits for an animation.
 */
import { Room } from './room';
import { paintSample, SAMPLE_CHANGES, SAMPLE_PAGES, wasAndNow, type SampleChange } from './sample-agreement';
import { wireTheme } from './theme';

const get = <T extends HTMLElement>(id: string): T => document.getElementById(id) as T;
const story = get('story');
const stage = get('room');
const calm = window.matchMedia('(prefers-reduced-motion: reduce)');
const KIND = { inserted: 'Inserted', deleted: 'Deleted', moved: 'Moved' } as const;

const found = new Set<number>();
let current: SampleChange = SAMPLE_CHANGES[3]!;
/** open: the rows are apart. near: they close round the reader. lit: the changes glow. page: one is brought close. */
let scene: 'open' | 'near' | 'lit' | 'page' | '' = '';

const room = new Room(stage, {
  back: 0.3,
  gap: get('open-words'),
  onPick: (page) => {
    if (scene === 'page') return;
    room.page(page);
    const change = SAMPLE_CHANGES.find((one) => one.page === page);
    if (!change || found.has(page)) return;
    found.add(page);
    tell(change);
    const left = SAMPLE_CHANGES.length - found.size;
    get('hunt').textContent = left ? `You found ${found.size}. ${left} to go, or keep scrolling.` : 'You found all twelve.';
  },
});

// ---------- the list and the panel at the end of the walk ----------

const rows = new Map<number, HTMLButtonElement>();
function tell(change: SampleChange): void {
  current = change;
  const { was, now } = wasAndNow(change);
  get('d-kind').textContent = KIND[change.kind];
  get('d-kind').dataset.kind = change.kind;
  get('d-name').textContent = change.name;
  get('d-was').textContent = was;
  get('d-now').textContent = now;
  for (const [page, row] of rows) {
    if (page === change.page) row.setAttribute('aria-current', 'true');
    else row.removeAttribute('aria-current');
  }
}
get('sample-list').replaceChildren(
  ...SAMPLE_CHANGES.map((change) => {
    const item = document.createElement('li');
    const row = document.createElement('button');
    row.type = 'button';
    row.className = 'rl-row';
    row.dataset.kind = change.kind;
    const bar = document.createElement('span');
    bar.className = 'land-tick';
    const name = document.createElement('span');
    name.className = 'land-name';
    name.textContent = change.name;
    const page = document.createElement('span');
    page.className = 'land-page';
    page.textContent = String(change.page);
    row.append(bar, name, page);
    row.addEventListener('click', () => {
      tell(change);
      room.page(change.page);
    });
    rows.set(change.page, row);
    item.append(row);
    return item;
  }),
);
tell(current);

// ---------- the walk ----------

const clamp = (value: number): number => Math.max(0, Math.min(1, value));
let shown = -1;
let frame = 0;
const between = (from: number, to: number): number => clamp((shown - from) / (to - from));
const soften = (value: number): number => 1 - (1 - value) ** 3;
function appear(element: HTMLElement, amount: number): void {
  element.style.opacity = amount.toFixed(3);
  element.style.visibility = amount < 0.01 ? 'hidden' : 'visible';
}
function walk(): void {
  frame = 0;
  const target = clamp((window.scrollY - story.offsetTop) / Math.max(1, story.offsetHeight - stage.offsetHeight));
  const before = shown;
  shown = shown < 0 || calm.matches ? target : shown + (target - shown) * 0.16;
  if (Math.abs(target - shown) < 0.0004) shown = target;
  if (shown !== before) {
    const opening = 1 - between(0.02, 0.12);
    appear(get('say-open'), opening);
    get('open-words').style.transform = `translateY(${(-(1 - opening) * 36).toFixed(1)}px)`;
    appear(get('say-find'), Math.min(between(0.13, 0.22), 1 - between(0.36, 0.41)));
    appear(get('say-lit'), Math.min(between(0.45, 0.52), 1 - between(0.63, 0.68)));
    get('scrim').style.opacity = Math.min(between(0.1, 0.2), 1 - between(0.62, 0.72)).toFixed(3);
    const inside = stage.clientWidth > 820 ? soften(between(0.82, 0.94)) : 0;
    for (const [id, side] of [['list-panel', -1], ['detail-panel', 1]] as const) {
      get(id).style.transform = `translateX(${(side * 102 * (1 - inside)).toFixed(2)}%)`;
      get(id).style.visibility = inside ? 'visible' : 'hidden';
    }
    const next = shown < 0.1 ? 'open' : shown < 0.41 ? 'near' : shown < 0.68 ? 'lit' : 'page';
    if (next !== scene) {
      scene = next;
      if (scene === 'page') {
        room.light(true);
        room.page(current.page);
      } else {
        room.page(0);
        room.light(scene === 'lit');
        room.open(scene === 'open');
      }
    }
  }
  if (shown !== target) frame = requestAnimationFrame(walk);
}
const follow = (): void => {
  frame ||= requestAnimationFrame(walk);
};
window.addEventListener('scroll', follow, { passive: true });
window.addEventListener('resize', follow);
document.addEventListener('keydown', (event) => {
  if (event.key === 'Escape' && room.at && scene !== 'page') room.page(0);
});
get('explore').addEventListener('click', () => window.scrollTo({ top: story.offsetTop + window.innerHeight * 1.25, behavior: calm.matches ? 'auto' : 'smooth' }));
wireTheme(() => room.repaint());

// The pages are drawn in the site's own serif: wait for it, but never for long.
const faces = Promise.all([document.fonts.load('400 14px "Source Serif 4"'), document.fonts.load('600 17px "Source Serif 4"')]);
void Promise.race([faces, new Promise((resolve) => setTimeout(resolve, 1200))])
  .catch(() => undefined)
  .then(() => {
    room.load({ count: SAMPLE_PAGES, changed: new Set(SAMPLE_CHANGES.map((change) => change.page)), paint: paintSample });
    scene = '';
    shown = -1;
    follow();
  });
