/**
 * The workspace around the redline: the room with every page in it, the list of changes, and the panel that tells one
 * change (was, now, reviewed). It shows what main.ts hands it, and tells main.ts which change the reader went to.
 *
 * App code: neither Producer nor Checker. It decides nothing about the redline and alters nothing in it.
 */
import { readChanges, type Change, type ChangeKind, type Piece } from './changes';
import type { PagesView } from './redline-view';
import { Room } from './room';
import { pageBoxesOf, paintPage } from './room-paint';
import { clearSides, showSides } from './side-by-side';

/** The three views of the redline. The last one used is remembered. */
export const REDLINE_VIEWS = ['everything', 'page', 'side'] as const;
export const VIEWS = [...REDLINE_VIEWS, 'insights'] as const;
export type View = (typeof VIEWS)[number];
const LABEL: Record<ChangeKind, string> = { inserted: 'Inserted', deleted: 'Deleted', moved: 'Moved', formatting: 'Formatting' };

const get = <T extends HTMLElement>(id: string): T => document.getElementById(id) as T;
const make = <K extends keyof HTMLElementTagNameMap>(tag: K, name: string, text = ''): HTMLElementTagNameMap[K] => {
  const element = document.createElement(tag);
  if (name) element.className = name;
  if (text) element.textContent = text;
  return element;
};
/** A name for a change is its words, without the comma or full stop it happens to begin with. */
const plain = (words: string): string => words.replace(/^[\s,;:.)\]]+/, '');
const CHEVRON = '<svg class="rl-chev" width="16" height="16" viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 7.5 10 12.5l5-5"></path></svg>';
const TICK = '<svg class="rl-seen" width="16" height="16" viewBox="0 0 20 20" role="img" aria-label="Reviewed"><path d="M4 10.5 8.5 15l8-9.5" fill="none" stroke="var(--rl-mov)" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"></path></svg>';

export interface Hooks {
  /** The reader went to change `n`: main.ts makes it the current one (and scrolls to it in the Page view). */
  goTo(n: number): void;
  viewChanged(view: View): void;
  /** The next or previous change was asked for from the keyboard: the same as the arrows in the panel. */
  step(by: number): void;
}

export class Everything {
  view: View;
  /** The view of the redline used last: a new comparison opens on it, not on Insights. */
  private redlineView: View;
  /** The reader has gone to a change: from then on, changing the view keeps it in sight. */
  touched = false;
  /** The last change was just reviewed: the panel says so, until the reader goes to a change again. */
  private closing = false;
  private readonly main = document.querySelector<HTMLElement>('.rl-main')!;
  private readonly stage = get('room');
  private readonly room: Room;
  private doc: HTMLElement | undefined;
  private pages: PagesView | undefined;
  private changes: Change[] = [];
  private readonly rows = new Map<number, HTMLButtonElement>();
  private readonly seen = new Set<number>();
  private current = 0;
  /** The page the reader scrolled to in the Page view; 0 while the page of the current change is the one in front. */
  private place = 0;
  /** The current change's words were folded away in the panel. */
  private folded = false;
  /** The page whose changes the panel holds, so that it is filled again only when the reader is on another one. */
  private listed = -1;
  private readonly pageRows = new Map<number, HTMLButtonElement>();
  private shownKind: ChangeKind | 'all' = 'all';
  private lighting = 0;
  private uncounted = 0;
  /** The one box with a change's words: it moves from row to row in the panel. */
  private readonly telling = get('detail-one');
  /** Another change was opened: once its words are in, bring them into the panel's view. */
  private showOpen = false;

  constructor(private readonly hooks: Hooks, view: View) {
    this.view = this.redlineView = view;
    this.room = new Room(this.stage, {
      back: 0.52,
      // Still unless the reader moves it: the computer is busy comparing, and later the reader is reading.
      drift: false,
      fill: 0.76,
      rise: 22,
      gap: get('idle-words'),
      // Where the detail panel will stand beside the open page, the page keeps clear of it.
      width: (n) => (this.roomy() && this.changesOn(n).length ? this.stage.clientWidth - 336 - 56 : this.stage.clientWidth * 0.86),
      shift: (n) => (this.roomy() && this.changesOn(n).length ? -168 : 0),
      onPick: (n) => this.pick(n),
      onHover: (n) => this.say(n),
    });
    this.empty();
    for (const one of VIEWS) get(`view-${one}`).addEventListener('click', () => this.show(one));
    for (const button of Array.from(document.querySelectorAll<HTMLButtonElement>('#summary [data-kind]'))) {
      button.addEventListener('click', () => {
        const kind = button.dataset.kind as ChangeKind;
        this.filter(this.shownKind === kind ? 'all' : kind);
      });
    }
    get('mark-reviewed').addEventListener('click', () => this.review());
    get('review-again').addEventListener('click', () => {
      this.seen.clear();
      this.render();
      if (this.changes[0]) this.choose(this.changes[0].n);
    });
    const strip = get('room-strip');
    const nearest = (event: PointerEvent): number => {
      const box = strip.getBoundingClientRect();
      const at = ((event.clientX - box.left) / box.width) * ((this.pages?.pages ?? 1) - 1) + 1;
      return (this.pages?.changed ?? []).reduce((best, page) => (Math.abs(page - at) < Math.abs(best - at) ? page : best), this.pages?.changed[0] ?? 0);
    };
    strip.addEventListener('pointermove', (event) => {
      if (this.room.at || !this.pages?.changed.length) return;
      this.room.turnTo(nearest(event));
      this.say(nearest(event));
    });
    strip.addEventListener('pointerleave', () => { if (!this.room.at) this.room.turnTo(0); this.say(0); });
    strip.addEventListener('click', (event) => { if (this.pages?.changed.length) this.pick(nearest(event as PointerEvent)); });
    document.addEventListener('keydown', (event) => {
      const tag = (event.target as HTMLElement).tagName;
      if (event.metaKey || event.ctrlKey || event.altKey || tag === 'INPUT' || tag === 'TEXTAREA' || !this.changes.length || this.main.closest('[inert]')) return;
      const key = event.key.toLowerCase();
      if (key === 'escape' && this.view === 'everything' && this.room.at) this.pick(0);
      else if (key === 'r') this.review();
      else if (key === 'j' || key === 'k') this.hooks.step(key === 'j' ? 1 : -1);
    });
    window.addEventListener('resize', () => { if (this.view === 'side') this.sides(); });
  }

  // ---------- the stages of a comparison ----------

  /** Nothing to show yet: blank sheets, parted for the two papers in the middle. */
  empty(): void {
    window.clearTimeout(this.lighting);
    this.doc = undefined;
    this.pages = undefined;
    this.changes = [];
    this.current = 0;
    this.touched = false;
    this.fresh();
    this.seen.clear();
    this.shownKind = 'all';
    this.main.dataset.stage = 'idle';
    this.view = this.redlineView;
    get('drawer-open').textContent = 'Menu';
    this.room.load({
      count: 96,
      changed: new Set(),
      paint: (canvas) => {
        canvas.width = 4;
        canvas.height = 4;
        const pen = canvas.getContext('2d')!;
        pen.fillStyle = getComputedStyle(document.documentElement).getPropertyValue('--rl-sheet');
        pen.fillRect(0, 0, 4, 4);
      },
    });
    this.room.light(false);
    this.room.open(true);
    clearSides(this.hosts());
    this.render();
  }

  /** The two documents are being compared: the rows close. */
  working(): void {
    window.clearTimeout(this.lighting);
    this.main.dataset.stage = 'loading';
    this.view = this.redlineView;
    get('drawer-open').textContent = 'Menu';
    // Nothing of the comparison before this one stays: no list, no open page, no panel over the progress and Cancel.
    this.doc = undefined;
    this.pages = undefined;
    this.changes = [];
    this.current = 0;
    this.touched = false;
    this.fresh();
    this.closing = false;
    this.seen.clear();
    this.shownKind = 'all';
    this.room.page(0);
    this.room.light(false);
    this.room.open(false);
    clearSides(this.hosts());
    this.list();
    this.strip();
    this.say(0);
    this.render();
  }

  /**
   * The redline is laid out: hang its pages, and light the ones that changed. `counted`: how many changes the Checker
   * confirmed, where it counts them the same way. If the list holds fewer, the reader is told, not left to assume.
   */
  ready(doc: HTMLElement, pages: PagesView | undefined, total: number, counted?: number): void {
    this.main.dataset.stage = 'done';
    this.main.toggleAttribute('data-blank', !pages);
    get('drawer-open').textContent = 'Changes';
    this.doc = doc;
    this.pages = pages;
    this.changes = pages ? readChanges(doc, total) : [];
    this.touched = false;
    this.current = 0;
    this.fresh();
    if (pages) {
      const boxes = pageBoxesOf(doc);
      const small = pages.pages > 400 ? 130 : pages.pages > 120 ? 200 : 280;
      const large = Math.round(980 * Math.min(1.5, Math.max(1, window.devicePixelRatio || 1)));
      this.room.load({
        count: boxes.length,
        changed: new Set(pages.changed),
        ratio: (n) => (boxes[n - 1]!.offsetHeight || 11) / (boxes[n - 1]!.offsetWidth || 8.5),
        paint: (canvas, n, how) => paintPage(canvas, boxes[n - 1]!, how.sharp ? large : small, how.marked),
      });
      get('room-hint').textContent = this.room.whole ? 'Open any page to read it.' : 'Drag to turn the room. Open any page to read it.';
      this.room.open(false);
      this.lighting = window.setTimeout(() => this.room.light(pages.changed.length > 0), 700);
    }
    this.uncounted = counted === undefined ? 0 : counted - this.changes.length;
    // Between two PDFs the comparison counts smaller pieces than the reader steps through; those figures stay on the
    // cover page and in the checks. The counts beside the list count its rows.
    if (counted === undefined && pages) {
      get('changes-total').textContent = String(this.changes.length);
      for (const cell of Array.from(document.querySelectorAll<HTMLElement>('#summary [data-kind]'))) {
        cell.querySelector('.rl-count')!.textContent = String(this.changes.filter((change) => change.kind === cell.dataset.kind).length);
      }
    }
    this.strip();
    this.list();
    this.say(0);
    this.show(this.view);
  }

  /** The theme changed: the pages in the room are painted in its paper and ink. */
  repaint(): void {
    this.room.repaint();
  }

  // ---------- which view ----------

  show(view: View): void {
    this.view = view;
    if (view !== 'insights') this.redlineView = view;
    if (view !== 'everything') this.room.page(0);
    this.main.dataset.view = view;
    for (const one of VIEWS) get(`view-${one}`).setAttribute('aria-pressed', String(one === view));
    // The notes about the document go where the reader goes.
    get({ everything: 'notes-room', page: 'notes-page', side: 'notes-side', insights: 'notes-insights' }[this.pages ? view : 'everything']).append(get('notes'));
    this.render();
    // main.ts lays the pages out for this view first: the room and the two sides are read from them.
    this.hooks.viewChanged(view);
    if (view === 'side') this.sides();
    if (view === 'everything') this.room.resume();
  }

  private fresh(): void {
    this.place = 0;
    this.folded = false;
    this.listed = -1;
  }

  /** The page in front of the reader: the panel holds the changes on it. */
  get page(): number {
    if (this.view === 'everything') return this.room.at;
    return this.place || (this.changes.find((change) => change.n === this.current)?.page ?? 0);
  }
  /** The change whose words are open in the panel. It is one of those on the page in front, or there is none. */
  private opened(): Change | undefined {
    const change = this.folded ? undefined : this.changes.find((one) => one.n === this.current);
    return change?.page === this.page ? change : undefined;
  }

  /** The first page with a change on it. */
  get firstPage(): number {
    return this.changes[0]?.page ?? 0;
  }

  /** Is this the change whose words are open in the panel? */
  tells(n: number): boolean {
    return this.opened()?.n === n;
  }

  private roomy = (): boolean => window.innerWidth > 860;
  private open = (): boolean => !!this.changesOn(this.room.at).length;
  private hosts = (): { was: HTMLElement; now: HTMLElement } => ({ was: get('side-was'), now: get('side-now') });
  private changesOn = (page: number): Change[] => (page ? this.changes.filter((change) => change.page === page) : []);

  private sides(): void {
    // With no change to stand on, the first page after the cover: both sides are then the same.
    if (this.doc && this.pages) showSides(this.doc, this.hosts(), this.page || Math.min(2, this.pages.pages), this.current);
  }

  // ---------- going to a change ----------

  /** A page was pressed in the room; 0 closes the open one. */
  private pick(page: number): void {
    if (this.main.dataset.stage !== 'done') return;
    if (!page || page === this.room.at) this.room.page(0);
    else {
      const here = this.changesOn(page);
      this.closing = false;
      this.folded = false;
      this.touched ||= here.length > 0;
      if (here.length && !here.some((one) => one.n === this.current)) this.hooks.goTo(here[0]!.n);
      this.room.page(page);
    }
    this.say(0);
    this.render();
  }

  /** From the list, the arrows or the keyboard. */
  choose(n: number): void {
    this.touched = true;
    this.closing = false;
    this.folded = false;
    this.place = 0;
    // A change is read in the redline.
    if (this.view === 'insights') this.show('page');
    this.hooks.goTo(n);
    const page = this.changes.find((change) => change.n === n)?.page;
    if (this.view === 'everything' && page) this.room.page(page);
    if (this.view === 'side') this.sides();
    document.body.removeAttribute('data-drawer');
    this.say(0);
    this.render();
  }

  /** `from`: the change the reader is at, which may be one they scrolled to. */
  step(by: number, from = this.current): void {
    const total = this.changes.length;
    if (!total) return;
    const at = this.changes.findIndex((change) => change.n === from);
    // In the room the first press goes to the change that is waiting, not past it.
    const next = this.view === 'everything' && !this.room.at && at >= 0 ? at : (at + by + total) % total;
    this.choose(this.changes[next]!.n);
  }

  /** main.ts says which change was gone to. */
  setCurrent(n: number): void {
    if (n === this.current && !this.place) return;
    if (n !== this.current) this.folded = false;
    this.current = n;
    this.place = 0;
    this.closing = false;
    this.render();
  }

  /**
   * The reader scrolled to another page: the panel turns to the changes on it. Scrolling within a page changes nothing
   * here, and never opens a change: only going to one does.
   */
  setPlace(page: number): void {
    if (page === this.page) return;
    this.place = page;
    this.closing = false;
    this.render();
  }

  /** A change was pressed in the panel: its words open under it, or fold away again. */
  private unfold(n: number): void {
    if (this.opened()?.n === n) {
      this.folded = true;
      this.render();
    } else this.choose(n);
  }

  private review(): void {
    if (!this.opened() || this.view === 'insights') return;
    this.seen.add(this.current);
    const at = this.changes.findIndex((change) => change.n === this.current);
    const next = [...this.changes.slice(at + 1), ...this.changes.slice(0, at)].find((change) => !this.seen.has(change.n));
    if (next) this.choose(next.n);
    else {
      this.closing = true;
      this.render();
    }
  }

  // ---------- the list, the strip and the panel ----------

  private filter(kind: ChangeKind | 'all'): void {
    this.shownKind = kind;
    this.render();
  }

  private list(): void {
    this.rows.clear();
    const items = this.changes.map((change) => {
      const item = make('li', '');
      const row = make('button', 'rl-row rl-change');
      row.type = 'button';
      row.dataset.kind = change.kind;
      const bar = make('span', 'rl-bar');
      bar.setAttribute('aria-hidden', 'true');
      row.append(bar, make('span', 'sr-only', `${LABEL[change.kind]}: `), make('span', 'rl-changewords', plain(change.words) || LABEL[change.kind]), make('span', 'rl-changepage', String(change.page)));
      row.addEventListener('click', () => this.choose(change.n));
      row.addEventListener('pointerenter', () => { if (this.view === 'everything' && !this.room.at) { this.room.turnTo(change.page); this.say(change.page); } });
      row.addEventListener('pointerleave', () => { if (this.view === 'everything' && !this.room.at) { this.room.turnTo(0); this.say(0); } });
      item.append(row);
      this.rows.set(change.n, row);
      return item;
    });
    get('change-list').replaceChildren(...items);
    get('review-bar').replaceChildren(...(this.changes.length <= 60 ? this.changes.map(() => make('span', '')) : [make('span', 'is-whole')]));
  }

  private strip(): void {
    const strip = get('room-strip');
    const pages = this.pages?.pages ?? 0;
    strip.replaceChildren(...Array.from({ length: pages }, (_, i) => {
      const rib = make('span', '');
      const here = this.changesOn(i + 1)[0];
      if (here) rib.dataset.kind = here.kind;
      else if (this.pages!.changed.includes(i + 1)) rib.dataset.kind = 'formatting';
      return rib;
    }));
  }

  private say(page: number): void {
    const count = this.changes.length;
    const pages = this.pages?.pages ?? 0;
    const here = this.changesOn(page || this.room.at);
    const on = page || this.room.at;
    get('room-where').textContent = !pages
      ? ''
      : !on
        ? `${pages} page${pages === 1 ? '' : 's'}, ${count} change${count === 1 ? '' : 's'}`
        : here.length
          ? `Page ${on}: ${here.length} change${here.length === 1 ? '' : 's'}${here[0]!.heading ? `, ${here[0]!.heading}` : ''}`
          : `Page ${on} has no marked changes.`;
  }

  private render(): void {
    const total = this.changes.length;
    const done = total > 0 && this.changes.every((change) => this.seen.has(change.n));
    const change = this.opened();
    const telling = this.main.dataset.stage === 'done' && total > 0 && this.view !== 'insights' && (this.view !== 'everything' || this.open());
    this.main.toggleAttribute('data-detail', telling);

    get('review-tally').textContent = this.main.hasAttribute('data-blank') && this.main.dataset.stage === 'done' ? 'The changes cannot be listed without the redline.' : !total ? 'No changes to review' : done ? `All ${total} reviewed` : `${this.seen.size} of ${total} reviewed`;
    const whole = get('review-bar').querySelector<HTMLElement>('.is-whole');
    if (whole) whole.style.setProperty('--done', `${(this.seen.size / Math.max(1, total)) * 100}%`);
    else Array.from(get('review-bar').children).forEach((part, i) => part.toggleAttribute('data-seen', this.seen.has(this.changes[i]?.n ?? 0)));
    for (const button of Array.from(document.querySelectorAll<HTMLElement>('#summary [data-kind]'))) button.setAttribute('aria-pressed', String(button.dataset.kind === this.shownKind));

    for (const one of this.changes) {
      const row = this.rows.get(one.n);
      if (!row) continue;
      row.parentElement!.hidden = this.shownKind !== 'all' && one.kind !== this.shownKind;
      const here = telling && one.n === this.current;
      if (here !== (row.getAttribute('aria-current') === 'true')) {
        if (here) {
          row.setAttribute('aria-current', 'true');
          row.scrollIntoView({ block: 'nearest' });
        } else row.removeAttribute('aria-current');
      }
      const tick = row.querySelector('.rl-seen');
      if (this.seen.has(one.n) && !tick) row.querySelector('.rl-changepage')!.insertAdjacentHTML('beforebegin', TICK);
      else if (!this.seen.has(one.n)) tick?.remove();
    }

    const closing = done && this.closing;
    get('detail-page').hidden = closing;
    this.pageList(change);
    get('detail-all').hidden = !closing;
    get<HTMLButtonElement>('mark-reviewed').disabled = !change;
    get('mark-reviewed').textContent = done ? 'All reviewed' : change && this.seen.has(change.n) ? 'Reviewed. Go to the next' : 'Mark as reviewed';
    if (done) get('detail-all-text').textContent = `${total === 1 ? 'The one change is' : `All ${total} changes are`} reviewed. The other ${Math.max(0, (this.pages?.pages ?? 1) - (this.pages?.changed.length ?? 0) - 1)} pages have no marked changes.${this.uncounted ? ` The cover page counts ${total + this.uncounted} changes and this list holds ${total}, so look through the pages as well.` : ''}`;
    if (!change) return;
    const kind = get('detail-kind');
    kind.textContent = LABEL[change.kind];
    kind.dataset.kind = change.kind;
    get('detail-title').textContent = change.heading || plain(change.words).split(' ').slice(0, 8).join(' ');
    this.tell(get('detail-was'), change.was, change.kind === 'inserted' ? 'Not in the original.' : '', change.kind);
    this.tell(get('detail-now'), change.now, change.kind === 'deleted' ? 'Not in the new version.' : '', change.kind);
    get('detail-same').hidden = change.kind !== 'formatting';
    if (this.showOpen) {
      this.showOpen = false;
      // The panel's own list is moved, never the page: the end of the words first, then the row they belong to.
      const list = get('page-changes');
      const item = this.telling.parentElement!;
      const top = item.getBoundingClientRect().top - list.getBoundingClientRect().top + list.scrollTop;
      if (top + item.offsetHeight > list.scrollTop + list.clientHeight) list.scrollTop = top + item.offsetHeight - list.clientHeight;
      if (top < list.scrollTop) list.scrollTop = top;
    }
  }

  /** The changes on the page in front, one row each; the open one has its words under it. */
  private pageList(open: Change | undefined): void {
    const page = this.page;
    const here = this.changesOn(page);
    if (page !== this.listed) {
      this.listed = page;
      const focused = get('page-changes').contains(document.activeElement);
      this.telling.remove();
      this.pageRows.clear();
      get('detail-where').textContent = page ? `Page ${page}` : '';
      get('detail-count').textContent = here.length ? `${here.length} change${here.length === 1 ? '' : 's'}` : 'No marked changes on this page.';
      get('page-changes').replaceChildren(...here.map((change) => {
        const item = make('li', '');
        const row = make('button', 'rl-row rl-onpage');
        row.type = 'button';
        row.dataset.kind = change.kind;
        const bar = make('span', 'rl-bar');
        bar.setAttribute('aria-hidden', 'true');
        row.append(bar, make('span', 'sr-only', `${LABEL[change.kind]}: `), make('span', 'rl-changewords', plain(change.words) || LABEL[change.kind]));
        row.insertAdjacentHTML('beforeend', CHEVRON);
        row.addEventListener('click', () => this.unfold(change.n));
        item.append(row);
        this.pageRows.set(change.n, row);
        return item;
      }));
      get('page-changes').scrollTop = 0;
      // The row that had the keyboard is gone: its place is taken by the row now open, or the first, or the page's name.
      if (focused) (this.pageRows.get(open?.n ?? 0) ?? this.pageRows.values().next().value ?? get('detail-where')).focus({ preventScroll: true });
    }
    for (const [n, row] of this.pageRows) {
      row.setAttribute('aria-expanded', String(n === open?.n));
      const tick = row.querySelector('.rl-seen');
      if (this.seen.has(n) && !tick) row.querySelector('.rl-chev')!.insertAdjacentHTML('beforebegin', TICK);
      else if (!this.seen.has(n)) tick?.remove();
    }
    const item = open && this.pageRows.get(open.n)?.parentElement;
    if (item && (this.telling.hidden || this.telling.parentElement !== item)) {
      item.append(this.telling);
      this.showOpen = true;
    }
    this.telling.hidden = !item;
  }

  private tell(into: HTMLElement, pieces: Piece[], none: string, kind: ChangeKind): void {
    into.classList.toggle('is-none', !pieces.length);
    into.replaceChildren(...(pieces.length ? pieces : [{ text: none || 'Nothing here.', changed: false }]).map((piece) => {
      const part = make('span', piece.changed ? 'rl-lit' : '', piece.text);
      if (piece.changed) part.dataset.kind = kind;
      return part;
    }));
  }
}
