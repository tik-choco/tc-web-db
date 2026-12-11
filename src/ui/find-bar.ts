/** The search and replace bar above the grid. */
import type { MessageKey } from '../i18n';
import type { FindOptions, Match } from '../lib/sheet/find';
import { compareMatches, nextMatch } from '../lib/sheet/find';
import { h } from './dom';

export interface FindHost {
  t(key: MessageKey, values?: Record<string, string | number>): string;
  matches(options: FindOptions, allSheets: boolean): Match[];
  /** The active cell. */
  current(): Match;
  show(match: Match): void;
  /** Replaces in the given cells as one undoable step. */
  replace(options: FindOptions, replacement: string, matches: Match[]): { replaced: number; skipped: number };
  /** Whether a filter keeps some rows out of the search. */
  filtered(allSheets: boolean): boolean;
  announce(text: string): void;
  closed(): void;
}

export interface FindBar {
  element: HTMLElement;
  open(replace: boolean): void;
  close(): void;
  isOpen(): boolean;
  /** Counts again after the cells, the selection or the language changed. */
  refresh(): void;
}

export function createFindBar(host: FindHost): FindBar {
  const { t } = host;
  let replacing = false;
  let timer: ReturnType<typeof setTimeout> | undefined;

  const field = (key: string): HTMLInputElement =>
    h('input', { type: 'text', 'data-key': key, autocomplete: 'off', spellcheck: 'false', autocapitalize: 'off' });
  const query = field('sheet-find');
  const replacement = field('sheet-replace');
  const count = h('output', { class: 'find-count', 'aria-live': 'polite' });
  const note = h('small', { class: 'note' });
  const button = (onclick: () => void): HTMLButtonElement => h('button', { type: 'button', onclick });
  const previous = button(() => step(-1));
  const next = button(() => step(1));
  const toggle = button(() => {
    replacing = !replacing;
    relabel();
  });
  const close = button(() => api.close());
  const one = button(() => replaceOne());
  const all = button(() => replaceAll());

  const checkbox = (): { input: HTMLInputElement; text: HTMLSpanElement; element: HTMLElement } => {
    const input = h('input', { type: 'checkbox', onchange: () => update() });
    const text = h('span');
    return { input, text, element: h('label', { class: 'check' }, input, text) };
  };
  const matchCase = checkbox();
  const wholeCell = checkbox();
  const select = (values: string[]): HTMLSelectElement =>
    h('select', { onchange: () => update() }, ...values.map((value) => h('option', { value })));
  const scope = select(['sheet', 'book']);
  const within = select(['values', 'formulas']);

  const replaceRow = h('div', { class: 'toolbar' }, replacement, one, all);
  const element = h(
    'div',
    { class: 'sheet-find', role: 'search', hidden: true },
    h('div', { class: 'toolbar' }, query, count, previous, next, toggle, close),
    replaceRow,
    h('div', { class: 'toolbar' }, matchCase.element, wholeCell.element, scope, within, note),
  );

  const options = (): FindOptions => ({
    query: query.value,
    matchCase: matchCase.input.checked,
    wholeCell: wholeCell.input.checked,
    formulas: within.value === 'formulas',
  });
  const allSheets = (): boolean => scope.value === 'book';

  function showCount(matches: Match[]): void {
    const at = matches.findIndex((m) => compareMatches(m, host.current()) === 0);
    count.textContent = !query.value
      ? ''
      : !matches.length
        ? t('noMatches')
        : at < 0
          ? t('matchCount', { n: matches.length })
          : t('matchPosition', { i: at + 1, n: matches.length });
  }

  function update(): void {
    clearTimeout(timer);
    if (element.hidden) return;
    note.textContent = host.filtered(allSheets()) ? t('findVisibleOnly') : '';
    showCount(query.value ? host.matches(options(), allSheets()) : []);
  }

  function step(direction: 1 | -1): void {
    clearTimeout(timer);
    const matches = host.matches(options(), allSheets());
    const i = nextMatch(matches, host.current(), direction);
    if (i >= 0) host.show(matches[i]!);
    showCount(matches);
  }

  /** Replaces in the active cell if it matches, then goes on to the next match. */
  function replaceOne(): void {
    const here = host.matches(options(), allSheets()).filter((m) => compareMatches(m, host.current()) === 0);
    if (here.length) {
      const result = host.replace(options(), replacement.value, here);
      host.announce(t('replaced', { n: result.replaced, skipped: result.skipped }));
    }
    step(1);
  }

  function replaceAll(): void {
    if (!query.value) return;
    const result = host.replace(options(), replacement.value, host.matches(options(), allSheets()));
    host.announce(t('replaced', { n: result.replaced, skipped: result.skipped }));
    update();
  }

  function relabel(): void {
    element.setAttribute('aria-label', t('findReplace'));
    const label = (el: HTMLElement, key: MessageKey): void => {
      el.setAttribute('aria-label', t(key));
      el.setAttribute('placeholder', t(key));
    };
    label(query, 'findQuery');
    label(replacement, 'replaceWith');
    previous.textContent = t('prev');
    next.textContent = t('next');
    toggle.textContent = t('toggleReplace');
    toggle.setAttribute('aria-expanded', String(replacing));
    close.textContent = t('close');
    one.textContent = t('replaceOne');
    all.textContent = t('replaceAll');
    matchCase.text.textContent = t('matchCase');
    wholeCell.text.textContent = t('wholeCell');
    scope.setAttribute('aria-label', t('findScope'));
    within.setAttribute('aria-label', t('findIn'));
    scope.options[0]!.textContent = t('scopeSheet');
    scope.options[1]!.textContent = t('scopeBook');
    within.options[0]!.textContent = t('inValues');
    within.options[1]!.textContent = t('inFormulas');
    replaceRow.hidden = !replacing;
  }

  query.addEventListener('input', () => {
    clearTimeout(timer);
    timer = setTimeout(update, 150);
  });
  element.addEventListener('keydown', (e) => {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Escape') {
      e.preventDefault();
      api.close();
    } else if (e.key === 'Enter' && e.target === query) {
      e.preventDefault();
      step(e.shiftKey ? -1 : 1);
    } else if (e.key === 'Enter' && e.target === replacement) {
      e.preventDefault();
      replaceOne();
    }
  });

  const api: FindBar = {
    element,
    open(replace) {
      replacing = replace || (!element.hidden && replacing);
      element.hidden = false;
      relabel();
      update();
      query.focus();
      query.select();
    },
    close() {
      clearTimeout(timer);
      element.hidden = true;
      host.closed();
    },
    isOpen: () => !element.hidden,
    refresh() {
      if (element.hidden) return;
      relabel();
      clearTimeout(timer);
      // Counting reads every cell, so a run of changes counts once.
      timer = setTimeout(update, 150);
    },
  };
  return api;
}
