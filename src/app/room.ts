/**
 * The room: every page of a document on the inside of a curved wall, with the reader standing inside it.
 *
 * It knows nothing about documents. It is given how many pages there are, which of them changed, and a function that
 * paints one page onto a canvas (room-paint.ts for the reader's own redline, sample-agreement.ts for the landing page).
 * It places the pages, turns, comes closer, and says which page was picked.
 *
 * Decoration for sighted readers: the pages are aria-hidden, and everything they do can also be done from the list of
 * changes. With "reduce motion" on, nothing drifts or glides: each move is made at once.
 */
export interface RoomPages {
  count: number;
  changed: ReadonlySet<number>;
  /** Paint page `n`. `marked`: show what changed. `sharp`: large enough to read. False: it cannot be painted now (it is not laid out). */
  paint(canvas: HTMLCanvasElement, n: number, how: { marked: boolean; sharp: boolean }): boolean | void;
  /** The shape of page `n`, height over width. Letter paper when left out. */
  ratio?(n: number): number;
}

export interface RoomOptions {
  /** How far back the reader stands, as a share of the wall's distance: .3 is close, .52 shows more of the wall. */
  back?: number;
  /** Turn very slowly while nobody is touching it. */
  drift?: boolean;
  /** Words that stand in the opening between the rows: the rows part by as much as these need. */
  gap?: HTMLElement;
  /** How much of the room's height and width an open page may take. */
  fill?: number;
  width?: (n: number) => number;
  /** Move an open page sideways, for example away from a panel on the right. */
  shift?: (n: number) => number;
  /** A page was pressed; 0 is the empty space around an open page. */
  /** Hold an open page this many pixels above the middle, for a bar along the foot. */
  rise?: number;
  onPick?: (n: number) => void;
  onHover?: (n: number) => void;
}

const DISTANCE = 900;
const PAGE_W = 210;
const PAGE_H = 272;
const STEP = 15;
const ROW = 288;
/** Per row away from the middle: how far it tips towards the reader (degrees) and leans in. */
const TIP = [5, 20, 33];
const LEAN = [0, 60, 170];

interface Pose { yaw: number; pitch: number; back: number; part: number; dy: number; dx: number }
interface Shape { rows: number; columns: number; step: number; radius: number; round: boolean }

export function shapeOf(count: number): Shape {
  const rows = count <= 4 ? 1 : count <= 24 ? 2 : count <= 138 ? 4 : 6;
  const columns = Math.max(1, Math.ceil(count / rows));
  const round = columns >= 24;
  const step = round ? 360 / columns : STEP;
  return { rows, columns, step, radius: Math.max(DISTANCE, (columns * 235) / (Math.PI * 2)), round };
}

export class Room {
  /** The page that is open, or 0. */
  at = 0;
  private readonly world: HTMLDivElement;
  private rows: HTMLDivElement[] = [];
  private sheets: Array<HTMLCanvasElement | undefined> = [];
  private done: Array<{ marked: boolean; sharp: boolean } | undefined> = [];
  /** Pages whose change shows even before the room is lit (ones the reader has opened). */
  private readonly known = new Set<number>();
  private pages: RoomPages = { count: 0, changed: new Set(), paint: () => undefined };
  private shape: Shape = shapeOf(1);
  private readonly now: Pose = { yaw: -7, pitch: 0, back: 270, part: 306, dy: 0, dx: 0 };
  private to: Pose = { ...this.now };
  private perspective = 760;
  private lit = false;
  private parted = true;
  private turned = 0;
  private lean = { x: 0, y: 0 };
  private hovered = 0;
  private held: { x: number; yaw: number; page: number; moved: boolean } | undefined;
  private openedAt = -Infinity;
  private frame = 0;
  private last = 0;
  private awake = true;
  private culledAt = Number.NaN;
  private queue: number[] = [];
  private readonly off: Array<() => void> = [];
  private readonly calm = window.matchMedia('(prefers-reduced-motion: reduce)');

  constructor(private readonly stage: HTMLElement, private readonly options: RoomOptions = {}) {
    this.world = document.createElement('div');
    this.world.className = 'room-world';
    this.world.setAttribute('aria-hidden', 'true');
    stage.prepend(this.world);
    this.now.back = this.to.back = DISTANCE * (options.back ?? 0.3);
    const on = <K extends keyof HTMLElementEventMap>(target: HTMLElement | Window, type: K, does: (event: HTMLElementEventMap[K]) => void): void => {
      target.addEventListener(type, does as EventListener);
      this.off.push(() => target.removeEventListener(type, does as EventListener));
    };
    on(stage, 'pointermove', (event) => this.moved(event));
    on(stage, 'pointerdown', (event) => this.pressed(event));
    on(stage, 'pointerleave', () => { this.lean = { x: 0, y: 0 }; this.hover(0); });
    on(window, 'pointerup', () => this.released());
    on(window, 'pointercancel', () => { this.held = undefined; stage.style.cursor = ''; });
    const size = new ResizeObserver(() => this.fit());
    size.observe(stage);
    if (options.gap) size.observe(options.gap);
    const sight = new IntersectionObserver((seen) => {
      this.awake = !!seen[seen.length - 1]?.isIntersecting;
      if (this.awake) this.wake();
    });
    sight.observe(stage);
    this.off.push(() => size.disconnect(), () => sight.disconnect());
  }

  /** Put a document on the wall. */
  load(pages: RoomPages): void {
    this.at = 0;
    this.hovered = 0;
    this.known.clear();
    this.stage.removeAttribute('data-open');
    this.pages = pages;
    this.shape = shapeOf(pages.count);
    const { rows, columns } = this.shape;
    this.sheets = [];
    this.done = [];
    this.rows = Array.from({ length: rows }, () => {
      const row = document.createElement('div');
      row.className = 'room-row';
      return row;
    });
    for (let n = 1; n <= pages.count; n++) {
      const sheet = document.createElement('canvas');
      const ratio = pages.ratio?.(n) ?? PAGE_H / PAGE_W;
      const height = Math.min(PAGE_H + 20, PAGE_W * ratio);
      const width = height / ratio;
      sheet.className = `room-page${pages.changed.has(n) ? ' is-changed' : ''}`;
      sheet.dataset.page = String(n);
      sheet.style.cssText = `width:${width.toFixed(1)}px;height:${height.toFixed(1)}px;left:${(-width / 2).toFixed(1)}px;top:${(-height / 2).toFixed(1)}px;--away:${Math.abs(((n - 1) % columns) - (columns - 1) / 2).toFixed(1)}`;
      sheet.width = 2;
      sheet.height = 2;
      sheet.style.transform = this.place(n);
      this.sheets[n] = sheet;
      this.rows[Math.floor((n - 1) / columns)]!.append(sheet);
    }
    this.world.replaceChildren(...this.rows);
    this.turned = 0;
    this.to.yaw = this.shape.round ? -7 : 0;
    this.now.part = Number.NaN;
    this.culledAt = Number.NaN;
    this.fit();
    Object.assign(this.now, this.to);
    this.put();
    this.wake();
  }

  /** Part the rows, for words in the middle; or bring them together. */
  open(parted: boolean): void {
    this.parted = parted;
    this.aim();
    this.wake();
  }

  /** Light the changes: the pages that are the same step back, the changed ones stay bright and show their marks. */
  light(on: boolean): void {
    this.lit = on;
    this.stage.toggleAttribute('data-lit', on);
    for (const n of this.pages.changed) if (this.done[n]) this.queue.unshift(n);
    this.wake();
  }

  /** Bring one page close enough to read; 0 puts it back. */
  page(n: number): void {
    if (this.at && this.at !== n) this.enlarge(this.at, false);
    if (!n) {
      if (this.at) {
        // A short wall is seen whole from the middle: it turns back there, or its far end would be left out of sight.
        this.to.yaw = this.whole ? 0 : this.angle(this.at);
        this.turned = 0;
      }
      this.at = 0;
      this.stage.removeAttribute('data-open');
      this.aim();
      this.wake();
      return;
    }
    if (!this.sheets[n]) return;
    if (n !== this.at) {
      this.hover(0);
      this.enlarge(n, true);
      this.openedAt = performance.now();
    }
    this.at = n;
    this.turned = 0;
    this.stage.setAttribute('data-open', '');
    if (this.pages.changed.has(n)) this.known.add(n);
    this.paint(n, true);
    this.approach(n);
    this.wake();
  }

  /** Face a page without opening it, and lift it off the wall. */
  turnTo(n: number): void {
    this.turned = 0;
    if (n && !this.whole) this.to.yaw = this.nearest(this.now.yaw, this.angle(n));
    this.hover(n, false);
    this.wake();
  }

  /** Paint everything again: the theme changed, or the document did. */
  repaint(): void {
    this.done.forEach((state, n) => {
      if (state && n) {
        if (n === this.at) this.paint(n, true);
        else {
          this.done[n] = undefined;
          this.queue.push(n);
        }
      }
    });
    this.wake();
  }

  /** The reader is back in the room: the pages in sight that could not be painted while another view was in front are painted now. */
  resume(): void {
    this.culledAt = Number.NaN;
    this.wake();
  }

  stop(): void {
    this.awake = false;
    cancelAnimationFrame(this.frame);
    for (const undo of this.off) undo();
    this.world.remove();
  }

  // ---------- where things are ----------

  /** The wall is short enough for every page to be in sight at once. There is nothing to turn to. */
  get whole(): boolean {
    return !this.shape.round && ((this.shape.columns - 1) / 2) * this.shape.step <= 53;
  }

  private rowOf = (n: number): number => Math.floor((n - 1) / this.shape.columns);
  private angle = (n: number): number => (((n - 1) % this.shape.columns) - (this.shape.columns - 1) / 2) * this.shape.step;
  /** Rows from the middle: -2, -1, 1, 2 for four rows; 0 for a single one. */
  private rank(row: number): number {
    const half = this.shape.rows / 2;
    return this.shape.rows === 1 ? 0 : row < half ? row - half : row - half + 1;
  }
  private rowY(row: number, part: number): number {
    const rank = this.rank(row);
    return rank ? Math.sign(rank) * (part + (Math.abs(rank) - 1) * ROW) : 0;
  }
  private reach(n: number): number {
    const rank = Math.abs(this.rank(this.rowOf(n)));
    return this.shape.radius - (rank ? LEAN[rank - 1]! : 0);
  }
  private nearest = (from: number, angle: number): number => (this.shape.round ? from + (((((angle - from + 540) % 360) + 360) % 360) - 180) : angle);
  private place(n: number, lift = 0, flat = false): string {
    const rank = this.rank(this.rowOf(n));
    const tip = flat || !rank ? 0 : -Math.sign(rank) * TIP[Math.abs(rank) - 1]!;
    return `rotateY(${-this.angle(n)}deg) translateZ(${-this.reach(n) + lift}px) rotateX(${tip}deg)`;
  }

  private fit(): void {
    const w = this.stage.clientWidth || 1;
    this.perspective = Math.max(430, Math.min(DISTANCE, w * 0.53));
    this.stage.style.perspective = `${this.perspective}px`;
    if (this.at) this.approach(this.at);
    else this.aim();
    this.wake();
  }

  /** Where to stand when no page is open. A short document gets a place from which all of it is in view. */
  private aim(): void {
    if (this.at) return;
    const { radius, round, columns, step, rows } = this.shape;
    let distance = DISTANCE * (1 + (this.options.back ?? 0.3));
    if (!round) {
      const w = this.stage.clientWidth * 0.46;
      const h = this.stage.clientHeight * 0.33;
      const a = (Math.min(70, ((columns - 1) / 2) * step) * Math.PI) / 180;
      for (distance = 520; distance < 2600; distance += 20) {
        const depth = distance - radius + radius * Math.cos(a);
        const x = radius * Math.sin(a) + (PAGE_W / 2) * Math.cos(a);
        if (depth > 200 && (x * this.perspective) / depth < w && (rows * (ROW / 2) * this.perspective) / distance < h) break;
      }
    }
    this.to.back = distance - radius;
    this.to.dy = 0;
    this.to.dx = 0;
    const words = this.options.gap?.offsetHeight ?? 160;
    const room = words + Math.min(96, this.stage.clientHeight * 0.1);
    this.to.part = this.parted ? 136 + room / 2 / (this.perspective / distance) : ROW / 2 + 5;
  }

  /** Where to stand to read page `n`. */
  private approach(n: number): void {
    const sheet = this.sheets[n]!;
    const w = this.options.width?.(n) ?? this.stage.clientWidth * 0.86;
    const height = parseFloat(sheet.dataset.h ?? '') || PAGE_H;
    const width = parseFloat(sheet.dataset.w ?? '') || PAGE_W;
    const scale = Math.min((this.stage.clientHeight * (this.options.fill ?? 0.8)) / height, w / width);
    this.to.yaw = this.nearest(this.now.yaw, this.angle(n));
    this.to.back = this.perspective / scale - this.reach(n);
    this.to.dy = -this.rowY(this.rowOf(n), this.to.part) - (this.options.rise ?? 0) / scale;
    this.to.dx = (this.options.shift?.(n) ?? 0) / scale;
  }

  /** The open page is laid out four times larger and scaled back, so that the browser draws it sharp. */
  private enlarge(n: number, on: boolean): void {
    const sheet = this.sheets[n];
    if (!sheet) return;
    if (!sheet.dataset.w) {
      sheet.dataset.w = String(parseFloat(sheet.style.width));
      sheet.dataset.h = String(parseFloat(sheet.style.height));
    }
    const w = Number(sheet.dataset.w) * (on ? 4 : 1);
    const h = Number(sheet.dataset.h) * (on ? 4 : 1);
    const scale = on ? ' scale(.25)' : '';
    sheet.classList.toggle('is-open', on);
    Object.assign(sheet.style, { transition: 'none', width: `${w}px`, height: `${h}px`, left: `${-w / 2}px`, top: `${-h / 2}px`, transform: this.place(n, 0, !on) + scale });
    void sheet.offsetWidth;
    sheet.style.transition = '';
    sheet.style.transform = this.place(n, 0, on) + scale;
  }

  // ---------- drawing ----------

  private paint(n: number, sharp: boolean): void {
    const sheet = this.sheets[n];
    if (!sheet) return;
    const marked = this.lit || this.known.has(n);
    if (this.pages.paint(sheet, n, { marked, sharp }) !== false) this.done[n] = { marked, sharp };
  }

  /** Paint what is waiting, for a few milliseconds: a long document fills in over some frames instead of holding the page up. */
  private paintSome(): boolean {
    const until = performance.now() + 7;
    while (this.queue.length && performance.now() < until) {
      const n = this.queue.shift()!;
      const state = this.done[n];
      const marked = this.lit || this.known.has(n);
      if (n === this.at ? state?.marked === marked && state.sharp : state && state.marked === marked) continue;
      this.paint(n, n === this.at);
    }
    return this.queue.length > 0;
  }

  /** Pages behind the reader are not drawn at all. */
  private cull(): void {
    this.culledAt = this.now.yaw;
    const wanted: Array<[number, number]> = [];
    for (let n = 1; n <= this.pages.count; n++) {
      const away = Math.abs(this.shape.round ? this.nearest(0, this.angle(n) - this.now.yaw) : this.angle(n) - this.now.yaw);
      const out = away > 84;
      this.sheets[n]!.classList.toggle('is-out', out);
      if (!out && !this.done[n]) wanted.push([away, n]);
    }
    if (wanted.length) this.queue = [...this.queue, ...wanted.sort((a, b) => a[0] - b[0]).map(([, n]) => n)];
  }

  private put(): void {
    const { yaw, pitch, back, dx, dy, part } = this.now;
    this.world.style.transform = `translateX(${dx.toFixed(1)}px) translateZ(${(this.perspective - back).toFixed(1)}px) rotateX(${pitch.toFixed(3)}deg) rotateY(${yaw.toFixed(3)}deg) translateY(${dy.toFixed(1)}px)`;
    this.rows.forEach((row, i) => (row.style.transform = `translateY(${this.rowY(i, part).toFixed(1)}px)`));
    if (!(Math.abs(this.culledAt - yaw) <= 3)) this.cull();
  }

  private wake(): void {
    if (this.frame || !this.awake || !this.pages.count) return;
    this.last = performance.now();
    this.frame = requestAnimationFrame((time) => this.tick(time));
  }

  private tick(time: number): void {
    this.frame = 0;
    const dt = Math.min(0.05, (time - this.last) / 1000 || 0.016);
    this.last = time;
    const still = this.calm.matches;
    const follow = still ? 1 : 1 - Math.exp(-dt * (this.at ? 5.2 : 4));
    const drifting = !still && !this.at && !this.held && this.options.drift !== false && this.shape.round;
    if (drifting) this.turned += dt * 0.55;
    const ease = still ? 0 : this.at ? 0.12 : 1;
    const goal: Pose = { ...this.to, yaw: this.to.yaw + (this.at ? 0 : this.turned) + this.lean.x * (this.whole ? 2.5 : 9) * ease, pitch: this.to.pitch - this.lean.y * (this.whole ? 1.5 : 3.5) * ease };
    let moving = false;
    for (const key of Object.keys(goal) as Array<keyof Pose>) {
      const d = goal[key] - this.now[key];
      if (Math.abs(d) > 0.02) moving = true;
      this.now[key] = Math.abs(d) < 0.02 ? goal[key] : this.now[key] + d * follow;
    }
    this.put();
    const painting = this.paintSome();
    if (this.awake && (moving || painting || drifting)) this.frame = requestAnimationFrame((next) => this.tick(next));
  }

  // ---------- the reader's hand ----------

  private hover(n: number, tell = true): void {
    if (n === this.hovered) return;
    if (this.hovered && this.hovered !== this.at) this.sheets[this.hovered]!.style.transform = this.place(this.hovered);
    this.hovered = n;
    if (n && n !== this.at) this.sheets[n]!.style.transform = this.place(n, 70);
    this.sheets.forEach((sheet, i) => sheet?.classList.toggle('is-near', i === n && n !== this.at));
    if (tell) this.options.onHover?.(n);
  }

  /**
   * Which page is under the pointer, worked out from where the pages stand. The browser is not asked: a page that lifts
   * or glides under the pointer would slip away from it, and browsers disagree about what is in front in 3D.
   * Between two pages the nearer one counts, so nowhere on the wall is dead. With a page open, only what is really there does.
   */
  private pageUnder(event: PointerEvent): number {
    if (!this.stage.contains(event.target as Node)) return 0;
    const box = this.stage.getBoundingClientRect();
    const x = event.clientX - box.left - box.width / 2;
    const y = event.clientY - box.top - box.height / 2;
    if (this.at && this.covers(this.at, x, y, 0)) return this.at;
    for (let n = 1; n <= this.pages.count; n++) {
      if (n !== this.at && !this.sheets[n]!.classList.contains('is-out') && this.covers(n, x, y, this.at ? 0 : 8)) return n;
    }
    return 0;
  }

  /** Is this point of the stage, counted from its middle, on page `n`? The same steps as `place()` and `put()`, in numbers. */
  private covers(n: number, x: number, y: number, margin: number): boolean {
    const sheet = this.sheets[n]!;
    const open = n === this.at;
    const w = (Number(sheet.dataset.w) || parseFloat(sheet.style.width)) / 2 + margin * 1.5;
    const h = (Number(sheet.dataset.h) || parseFloat(sheet.style.height)) / 2 + margin;
    const rank = this.rank(this.rowOf(n));
    const turn = (degrees: number): [number, number] => [Math.cos((degrees * Math.PI) / 180), Math.sin((degrees * Math.PI) / 180)];
    const [tipC, tipS] = turn(open || !rank ? 0 : -Math.sign(rank) * TIP[Math.abs(rank) - 1]!);
    const [yawC, yawS] = turn(this.now.yaw - this.angle(n));
    const [pitchC, pitchS] = turn(this.now.pitch);
    const corners: Array<[number, number]> = [];
    for (const [u, v] of [[-w, -h], [w, -h], [w, h], [-w, h]] as const) {
      const deep = v * tipS - this.reach(n);
      const across = u * yawC + deep * yawS;
      const away = deep * yawC - u * yawS;
      const down = v * tipC + this.rowY(this.rowOf(n), this.now.part) + this.now.dy;
      const near = this.now.back - (down * pitchS + away * pitchC);
      // Beside or behind the reader: it cannot be pressed.
      if (near < 40) return false;
      corners.push([((across + this.now.dx) * this.perspective) / near, ((down * pitchC - away * pitchS) * this.perspective) / near]);
    }
    return corners.every(([ax, ay], i) => {
      const [bx, by] = corners[(i + 1) % 4]!;
      return (bx - ax) * (y - ay) - (by - ay) * (x - ax) >= 0;
    });
  }

  private moved(event: PointerEvent): void {
    if (this.held) {
      const dx = event.clientX - this.held.x;
      if (Math.abs(dx) > 8 && !this.held.moved) {
        this.held.moved = true;
        this.stage.style.cursor = 'grabbing';
      }
      if (!this.held.moved) return;
      if (!this.at) {
        const yaw = this.held.yaw - dx * 0.11;
        const end = ((this.shape.columns - 1) / 2) * this.shape.step;
        this.to.yaw = this.shape.round ? yaw : Math.max(-end, Math.min(end, yaw));
      }
    } else if (event.pointerType === 'mouse') {
      const box = this.stage.getBoundingClientRect();
      this.lean = { x: ((event.clientX - box.left) / box.width) * 2 - 1, y: ((event.clientY - box.top) / box.height) * 2 - 1 };
      const under = this.pageUnder(event);
      this.stage.toggleAttribute('data-over', under > 0 && !this.held);
      this.hover(this.at ? 0 : under);
    }
    this.wake();
  }

  private pressed(event: PointerEvent): void {
    if (event.button || (event.target as Element).closest('a, button, input, aside, [data-solid]')) return;
    this.held = { x: event.clientX, yaw: this.to.yaw + this.turned, page: this.pageUnder(event), moved: false };
    this.to.yaw += this.turned;
    this.turned = 0;
  }

  private released(): void {
    const held = this.held;
    this.held = undefined;
    this.stage.style.cursor = '';
    // The second half of a double click is not a wish to close what the first half opened.
    if (held && !held.moved && (held.page || this.at) && performance.now() - this.openedAt > 500) this.options.onPick?.(held.page === this.at ? 0 : held.page);
    this.wake();
  }
}
