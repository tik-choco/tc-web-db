/** Dialogs of the spreadsheet: column menu, sorting, filtering and the list of shortcuts. */
import type { MessageKey } from '../i18n';
import type { ColumnFilter } from '../lib/sheet/filter';
import { dialog, h } from './dom';

type Translate = (key: MessageKey, values?: Record<string, string | number>) => string;

/** More distinct values than this are not listed one by one. */
const MAX_LISTED = 5000;

export interface MenuItem {
  label: string;
  run: () => void;
}

/** A list of actions; the chosen one runs after the dialog has closed. */
export async function menuDialog(t: Translate, title: string, items: MenuItem[]): Promise<void> {
  const chosen: { run?: () => void } = {};
  const buttons = items.map((item) =>
    h(
      'button',
      {
        type: 'button',
        onclick: (event) => {
          chosen.run = item.run;
          (event.currentTarget as HTMLElement).closest('dialog')!.close();
        },
      },
      item.label,
    ),
  );
  await dialog(title, [h('div', { class: 'menu-list' }, ...buttons)], t('close'), null);
  chosen.run?.();
}

const check = (label: string, checked: boolean): { element: HTMLElement; input: HTMLInputElement } => {
  const input = h('input', { type: 'checkbox' });
  input.checked = checked;
  return { input, element: h('label', { class: 'check' }, input, label) };
};

export interface SortRequest {
  range: string;
  columns: [col: number, label: string][];
  column: number;
  descending: boolean;
  /** The selection leaves out data columns that could move along. */
  expandable: boolean;
}

export interface SortAnswer {
  column: number;
  descending: boolean;
  header: boolean;
  expand: boolean;
}

export async function sortDialog(t: Translate, request: SortRequest): Promise<SortAnswer | null> {
  const column = h('select', {}, ...request.columns.map(([col, label]) => h('option', { value: col }, label)));
  column.value = String(request.column);
  const order = h(
    'select',
    {},
    h('option', { value: 'asc' }, t('sortAscending')),
    h('option', { value: 'desc' }, t('sortDescending')),
  );
  order.value = request.descending ? 'desc' : 'asc';
  const header = check(t('sortHeader'), true);
  const expand = check(t('sortExpand'), true);
  const body = [
    h('label', { class: 'stacked' }, t('sortColumn'), column),
    h('label', { class: 'stacked' }, t('sortOrder'), order),
    header.element,
    request.expandable && expand.element,
  ];
  if (!(await dialog(t('sortTitle', { range: request.range }), body, t('sortRun'), t('cancel')))) return null;
  return {
    column: Number(column.value),
    descending: order.value === 'desc',
    header: header.input.checked,
    expand: request.expandable && expand.input.checked,
  };
}

/** `undefined`: cancelled. `null`: this column is no longer filtered. */
export async function filterDialog(
  t: Translate,
  title: string,
  values: string[],
  current: ColumnFilter | undefined,
): Promise<ColumnFilter | null | undefined> {
  const listed = values.length <= MAX_LISTED;
  const byText = current?.kind === 'contains' || !listed;
  const mode = (label: MessageKey, checked: boolean): { element: HTMLElement; input: HTMLInputElement } => {
    const input = h('input', { type: 'radio', name: 'filter-mode' });
    input.checked = checked;
    return { input, element: h('label', { class: 'check' }, input, t(label)) };
  };
  const useText = mode('filterByText', byText);
  const useValues = mode('filterByValues', !byText);
  useValues.input.disabled = !listed;

  const text = h('input', {
    type: 'text',
    'aria-label': t('filterByText'),
    autocomplete: 'off',
    oninput: () => {
      useText.input.checked = true;
    },
  });
  if (current?.kind === 'contains') text.value = current.text;

  const excluded = current?.kind === 'values' ? current.excluded : new Set<string>();
  const boxes = listed
    ? values.map((value) => ({ value, ...check(value === '' ? t('filterBlank') : value, !excluded.has(value)) }))
    : [];
  const setAll = (checked: boolean): void => {
    useValues.input.checked = true;
    for (const box of boxes) box.input.checked = checked;
  };
  const list = h('div', { class: 'filter-values', onchange: () => (useValues.input.checked = true) });
  list.append(...boxes.map((box) => box.element));

  const body = [
    useText.element,
    text,
    useValues.element,
    listed
      ? h(
          'div',
          { class: 'toolbar' },
          h('button', { type: 'button', onclick: () => setAll(true) }, t('filterSelectAll')),
          h('button', { type: 'button', onclick: () => setAll(false) }, t('filterSelectNone')),
        )
      : h('p', {}, t('filterTooMany')),
    listed && list,
    h('p', { class: 'note' }, t('filterNotSaved')),
  ];
  if (!(await dialog(title, body, t('filterApply'), t('cancel')))) return undefined;

  if (useText.input.checked) return text.value ? { kind: 'contains', text: text.value } : null;
  const unchecked = new Set(boxes.filter((box) => !box.input.checked).map((box) => box.value));
  return unchecked.size ? { kind: 'values', excluded: unchecked } : null;
}

const SHORTCUTS: [keys: string, description: MessageKey][] = [
  ['↑ ↓ ← →', 'keyMove'],
  ['Ctrl + ↑ ↓ ← →', 'keyEdge'],
  ['Shift + ↑ ↓ ← →', 'keyExtend'],
  ['Enter / Shift + Enter', 'keyEnter'],
  ['Tab / Shift + Tab', 'keyTab'],
  ['F2', 'keyEdit'],
  ['Alt + Enter', 'keyNewline'],
  ['Esc', 'keyEscape'],
  ['Delete / Backspace', 'keyClear'],
  ['Ctrl + Z / Ctrl + Y', 'keyUndo'],
  ['Ctrl + C / X / V', 'keyClipboard'],
  ['Home', 'keyRowStart'],
  ['Ctrl + Home / Ctrl + End', 'keyCorners'],
  ['PageUp / PageDown', 'keyPage'],
  ['Shift + Space / Ctrl + Space', 'keyRowCol'],
  ['Ctrl + A', 'keyAll'],
  ['Ctrl + D / Ctrl + R', 'keyFill'],
  ['Ctrl + ; / Ctrl + Shift + ;', 'keyDateTime'],
  ['Ctrl + S', 'keySave'],
  ['Ctrl + F / Ctrl + H', 'keyFind'],
  ['Enter / Shift + Enter', 'keyFindStep'],
  ['Alt + ↓', 'keyMenu'],
];

export function helpDialog(t: Translate): void {
  const mac = /Mac|iPhone|iPad/.test(navigator.platform);
  // Ctrl+Space and Cmd+H belong to the system on a Mac, so Ctrl stays for those.
  const keys = (text: string): string =>
    mac && !text.includes('Space') && !text.includes('+ H') ? text.replaceAll('Ctrl', '⌘') : text;
  const rows = SHORTCUTS.map(([combo, label]) =>
    h('tr', {}, h('th', { scope: 'row' }, h('kbd', {}, keys(combo))), h('td', {}, t(label))),
  );
  const table = h('div', { class: 'shortcut-list' }, h('table', {}, h('tbody', {}, ...rows)));
  void dialog(t('shortcuts'), [table], t('close'), null);
}
