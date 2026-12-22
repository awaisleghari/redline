/**
 * The Insights view: what the changes touch that a lawyer asks about first. Figures and dates, defined terms, and
 * cross-references, worked out from the redline on the screen by the fixed rules in src/producer/legal-intel/.
 *
 * App code: neither Producer nor Checker. It reads the redline and alters nothing in it, or in any download. It runs in
 * the browser, sends nothing anywhere and keeps nothing.
 */
import type { CrossRefIssue, DefinedTermRipple, FigureCategory, FigureChange, JumpTarget, LegalInsightsDoc, LegalInsightsReport } from '../producer/legal-intel';

type Kind = 'figures' | 'terms' | 'refs';
const KINDS = ['figures', 'terms', 'refs'] as const;
type Filter = FigureCategory | 'error' | 'warning';

const CATEGORY: Record<FigureCategory, string> = { currency: 'Amounts', percentage: 'Percentages', duration: 'Periods', date: 'Dates', threshold: 'Ratios' };
const ONE: Record<FigureCategory, string> = { currency: 'Amount', percentage: 'Percentage', duration: 'Period', date: 'Date', threshold: 'Ratio' };
const SEVERITY = { error: 'Not found', warning: 'Renumbered' } as const;
const STATUS = { modified: 'Definition changed', added: 'New definition', deleted: 'Definition deleted' } as const;
const NONE: Record<Kind, string> = {
  figures: 'No amounts, percentages, periods, dates or ratios were found among the changes.',
  terms: 'No definition was found to be added, deleted or changed.',
  refs: 'No cross-reference was found to be broken or renumbered by these changes.',
};

const get = <T extends HTMLElement>(id: string): T => document.getElementById(id) as T;
const make = <K extends keyof HTMLElementTagNameMap>(tag: K, name: string, ...inside: (string | Node)[]): HTMLElementTagNameMap[K] => {
  const element = document.createElement(tag);
  if (name) element.className = name;
  element.append(...inside);
  return element;
};
const counted = (n: number, one: string): string => `${n} ${one}${n === 1 ? '' : 's'}`;

export interface InsightsHooks {
  /** Show this part of the redline; `stop` is the change it belongs to, if it is one. */
  jump(part: HTMLElement, stop: number | undefined): void;
  say(message: string): void;
}

export class Insights {
  private report: LegalInsightsReport | undefined;
  private doc: LegalInsightsDoc | undefined;
  private failed = false;
  private work: (() => Promise<void>) | undefined;
  private working: Promise<void> | undefined;
  private waiting = 0;
  /** Which comparison the answers are for: an answer that arrives after a new one has begun is dropped. */
  private round = 0;
  private kind: Kind = 'figures';
  private filter: Filter | undefined;
  private readonly opened = new Set<string>();
  private places = new Map<JumpTarget, HTMLElement>();
  private scrolled = 0;
  private readonly view = get('insights-view');

  constructor(private readonly hooks: InsightsHooks) {
    for (const kind of KINDS) {
      get(`insights-${kind}`).addEventListener('click', () => {
        this.kind = kind;
        this.filter = undefined;
        this.render();
      });
    }
    get('insights-copy').addEventListener('click', () => void this.copy('figuresPlainText', 'Digest copied'));
    get('insights-copy-all').addEventListener('click', () => void this.copy('fullPlainText', 'All insights copied'));
    this.view.addEventListener('scroll', () => { if (this.view.clientHeight) this.scrolled = this.view.scrollTop; }, { passive: true });
  }

  /** The comparison is gone, or a new one begins. */
  reset(): void {
    this.round += 1;
    window.clearTimeout(this.waiting);
    this.report = undefined;
    this.doc = undefined;
    this.failed = false;
    this.work = undefined;
    this.working = undefined;
    this.kind = 'figures';
    this.filter = undefined;
    this.opened.clear();
    this.places = new Map();
    this.scrolled = 0;
    this.render();
  }

  /** The redline is on the screen. The rules are run a moment later, when the screen is still, or at once if asked for. */
  ready(root: ParentNode, read: (from: typeof import('./legal-insights-adapter')) => Promise<LegalInsightsDoc>): void {
    const round = this.round;
    const run = async (): Promise<void> => {
      try {
        const [adapter, engine] = await Promise.all([import('./legal-insights-adapter'), import('../producer/legal-intel')]);
        const doc = await read(adapter);
        const report = engine.analyzeLegalInsights(doc);
        if (round !== this.round) return;
        this.place(report, (target) => adapter.placeOf(root, doc, target));
        report.digest = {
          figuresPlainText: engine.formatFiguresDigestPlainText(report),
          figuresMarkdown: engine.formatFiguresDigestMarkdown(report),
          fullPlainText: engine.formatFullInsightsPlainText(report),
          fullMarkdown: engine.formatFullInsightsMarkdown(report),
        };
        this.report = report;
        this.doc = doc;
      } catch {
        if (round !== this.round) return;
        this.failed = true;
      }
      this.render();
    };
    this.work = () => {
      window.clearTimeout(this.waiting);
      return (this.working ??= run());
    };
    this.waiting = window.setTimeout(() => void this.work?.(), 1500);
  }

  /** What was found, for the downloads that are made from it; nothing if it could not be worked out. */
  async found(): Promise<{ doc: LegalInsightsDoc; report: LegalInsightsReport } | undefined> {
    await this.work?.();
    return this.doc && this.report ? { doc: this.doc, report: this.report } : undefined;
  }

  /** The reader opened the view. */
  shown(): void {
    void this.work?.();
    this.view.scrollTop = this.scrolled;
  }

  /**
   * Find the place of each finding in the redline on the screen, and take its page number from there: the rules know
   * the page of an unchanged clause of a PDF only in the PDF itself, and the pages of the redline are numbered otherwise.
   */
  private place(report: LegalInsightsReport, find: (target: JumpTarget) => HTMLElement | undefined): void {
    this.places = new Map();
    const put = (target: JumpTarget): number => {
      const part = find(target);
      const page = Number(part?.closest<HTMLElement>('.page-box')?.dataset.page) || 0;
      if (part && page) this.places.set(target, part);
      return page;
    };
    for (const one of report.figures) one.page = put(one.jump);
    for (const one of report.definedTerms) {
      one.definitionPage = put(one.definitionJump);
      for (const usage of one.usages) usage.page = put(usage.jump);
    }
    for (const one of [...report.crossRefs, ...report.unfoundBefore]) one.page = put(one.jump);
  }

  private async copy(which: 'figuresPlainText' | 'fullPlainText', done: string): Promise<void> {
    if (!this.report) return;
    try {
      await navigator.clipboard.writeText(this.report.digest[which]);
      this.hooks.say(done);
    } catch {
      this.hooks.say('Your browser did not allow copying.');
    }
  }

  // ---------- what is on the screen ----------

  private render(): void {
    const { report } = this;
    const total = report?.counts.total;
    get('insights-total').textContent = total ? String(total) : '';
    const counts: Record<Kind, number | undefined> = { figures: report?.counts.figures, terms: report?.counts.definedTerms, refs: report?.counts.crossRefs };
    for (const kind of KINDS) {
      get(`insights-${kind}`).setAttribute('aria-pressed', String(kind === this.kind));
      get(`insights-${kind}-count`).textContent = counts[kind] === undefined ? '' : String(counts[kind]);
    }
    get('insights-copy').hidden = this.kind !== 'figures';
    get<HTMLButtonElement>('insights-copy').disabled = !report?.counts.figures;
    get<HTMLButtonElement>('insights-copy-all').disabled = !total;

    const none = get('insights-none');
    none.hidden = !!counts[this.kind];
    none.textContent = this.failed ? 'The insights could not be worked out for this redline. The redline itself is not affected.' : report ? NONE[this.kind] : 'Reading the changes…';
    this.filters();
    const rows = !report
      ? []
      : this.kind === 'figures'
        ? report.figures.filter((one) => !this.filter || one.category === this.filter).map((one) => this.figure(one))
        : this.kind === 'terms'
          ? report.definedTerms.map((one) => this.term(one))
          : report.crossRefs.filter((one) => !this.filter || one.severity === this.filter).map((one) => this.ref(one));
    get('insights-list').replaceChildren(...rows);
    const before = this.kind === 'refs' && !this.filter ? (report?.unfoundBefore ?? []) : [];
    get('insights-before').hidden = !before.length;
    get('insights-before').replaceChildren(...(before.length ? this.before(before) : []));
  }

  /** The counts of each sort, which are also the filters. One sort alone needs none. */
  private filters(): void {
    const tally = new Map<Filter, number>();
    const add = (sort: Filter): void => void tally.set(sort, (tally.get(sort) ?? 0) + 1);
    if (this.kind === 'figures') this.report?.figures.forEach((one) => add(one.category));
    if (this.kind === 'refs') this.report?.crossRefs.forEach((one) => add(one.severity));
    const box = get('insights-filters');
    box.hidden = tally.size < 2;
    box.replaceChildren(...[...tally].map(([sort, n]) => {
      const button = make('button', 'rl-card rl-btn', make('span', 'rl-count', String(n)), sort === 'error' || sort === 'warning' ? SEVERITY[sort] : CATEGORY[sort]);
      button.type = 'button';
      button.dataset.sort = sort;
      button.setAttribute('aria-pressed', String(this.filter === sort));
      button.addEventListener('click', () => {
        this.filter = this.filter === sort ? undefined : sort;
        this.render();
        // The buttons were made anew: the keyboard stays where it was.
        box.querySelector<HTMLElement>(`[data-sort="${sort}"]`)?.focus();
      });
      return button;
    }));
  }

  /** One finding: where it is on the left, what it is on the right. Pressing it goes there, if its place was found. */
  private row(target: JumpTarget, where: string, page: number, ...what: Node[]): HTMLButtonElement {
    const part = this.places.get(target);
    const row = make('button', 'rl-find rl-btn', make('span', 'rl-findwhere', make('span', 'rl-findclause', where), make('span', 'rl-findpage', part ? `Page ${page}` : 'Its place on the page was not found')), make('span', 'rl-findwhat', ...what));
    row.type = 'button';
    row.disabled = !part;
    row.addEventListener('click', () => { if (part) this.hooks.jump(part, target.stopId); });
    return row;
  }

  private figure(one: FigureChange): HTMLElement {
    const change = make('span', 'rl-findchange');
    if (one.before) change.append(make('span', 'sr-only', 'Was: '), make('span', 'rl-del', one.before), ' ');
    if (one.after) change.append(make('span', 'sr-only', 'Now: '), make('span', 'rl-ins', one.after));
    const sort = `${ONE[one.category]}${one.changeKind === 'added' ? ', added' : one.changeKind === 'removed' ? ', deleted' : ''}`;
    return make('li', '', this.row(one.jump, one.clauseLabel, one.page, change, make('span', 'rl-findsort', sort), make('span', 'rl-findcontext', one.contextSnippet)));
  }

  private term(one: DefinedTermRipple): HTMLElement {
    const what: Node[] = [make('span', 'rl-findname', `“${one.term}”`)];
    const status = make('span', 'rl-findsort', STATUS[one.status]);
    if (one.status === 'deleted' && one.usages.length) status.dataset.severity = 'error';
    what.push(status);
    for (const [label, words] of [['Was', one.beforeSnippet], ['Now', one.afterSnippet]] as const) {
      if (words) what.push(make('span', 'rl-findlabel', label), make('span', 'rl-findwords', words));
    }
    const item = make('li', '', this.row(one.definitionJump, one.definitionClauseLabel, one.definitionPage, ...what));
    const n = one.usages.length;
    if (!n) {
      item.append(make('p', 'rl-findnone', 'Not used anywhere else.'));
      return item;
    }
    item.append(...this.more(
      one.id,
      one.status === 'deleted' ? `Still used in ${counted(n, 'place')}` : `Used in ${counted(n, 'other place')}`,
      () => one.usages.map((usage) => make('li', '', this.row(usage.jump, usage.clauseLabel, usage.page, make('span', 'rl-findcontext', usage.snippet)))),
    ));
    return item;
  }

  /** The references that this revision did not break: folded away, with what they are likely to be. */
  private before(refs: CrossRefIssue[]): HTMLElement[] {
    return [
      ...this.more('before', `${refs.length} more could not be checked`, () => [
        make('li', 'rl-findnote', 'These rules found no such clause or schedule in either version. The reference may name a law or another document, or a part that the rules cannot read.'),
        ...refs.map((one) => make('li', '', this.row(one.jump, one.clauseLabel, one.page, make('span', 'rl-findname', one.referenceText), make('span', 'rl-findcontext', one.contextSnippet)))),
      ]),
    ];
  }

  /** A button that unfolds a list under it. The rows are made when they are first asked for. */
  private more(id: string, words: string, rows: () => HTMLElement[]): [HTMLButtonElement, HTMLUListElement] {
    const uses = make('ul', 'rl-uses');
    uses.id = `uses-${id}`;
    const more = make('button', 'rl-ghost rl-btn rl-findmore', words);
    more.insertAdjacentHTML('beforeend', '<svg class="rl-chev" width="14" height="14" viewBox="0 0 14 14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3.5 5.25 7 8.75l3.5-3.5"></path></svg>');
    more.type = 'button';
    more.setAttribute('aria-controls', uses.id);
    const set = (open: boolean): void => {
      more.setAttribute('aria-expanded', String(open));
      uses.hidden = !open;
      if (open) uses.replaceChildren(...rows());
    };
    more.addEventListener('click', () => {
      const open = !this.opened.has(id);
      if (open) this.opened.add(id);
      else this.opened.delete(id);
      set(open);
    });
    set(this.opened.has(id));
    return [more, uses];
  }

  private ref(one: CrossRefIssue): HTMLElement {
    const sort = make('span', 'rl-findsort', one.printsError ? 'Word shows an error here' : one.reasonKind === 'word_field_error' ? 'Its bookmark is missing' : SEVERITY[one.severity]);
    sort.dataset.severity = one.severity;
    return make('li', '', this.row(one.jump, one.clauseLabel, one.page, make('span', 'rl-findname', one.referenceText), sort, make('span', 'rl-findreason', one.reason), make('span', 'rl-findcontext', one.contextSnippet)));
  }
}
