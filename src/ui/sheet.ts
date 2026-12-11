import type { MessageKey } from '../i18n';
import { parseCsv, toCsvFile, type CsvValue } from '../lib/csv';
import { decodeText } from '../lib/encoding';
import { axisLayout, type AxisLayout } from '../lib/sheet/axis';
import { nowInputs } from '../lib/sheet/date';
import { columnValues, filteredRows, stepVisible, type SheetFilter } from '../lib/sheet/filter';
import { applyReplace, findMatches, planReplace, type Match } from '../lib/sheet/find';
import { sortRange, sortScope } from '../lib/sheet/sort';
import { backupFileName, parseBackup, writeBackup } from '../lib/sheet/backup';
import { Calc, CellError, exportValue } from '../lib/sheet/calc';
import { computedRows, rowsToInputs } from '../lib/sheet/convert';
import { TEXT_FORMAT, adjustDecimals } from '../lib/sheet/numfmt';
import { MAX_ROWS, colName } from '../lib/sheet/formula';
import {
  MAX_BOOK_NAME,
  addBooks,
  deleteBook,
  deleteBrokenBook,
  isBroken,
  listBooks,
  loadBook,
  makeBook,
  nextBookName,
  openLibrary,
  saveBook,
  setLastBook,
  uniqueBookName,
  type Book,
  type BookMeta,
  type NewBook,
} from '../lib/sheet/library';
import {
  SIZE_LIMITS,
  addSheet,
  checkSheetName,
  clampSize,
  clearRect,
  columnTable,
  copyRect,
  deleteLines,
  deleteSheet,
  editText,
  ensureSize,
  enterValue,
  fillRect,
  findSheet,
  getFormat,
  getRaw,
  getSize,
  growTable,
  key,
  newSheet,
  parseKey,
  parseTsv,
  pasteArea,
  pasteBlock,
  renameSheet,
  setFormat,
  setRaw,
  setSize,
  sizesOf,
  tableAt,
  toTsv,
  uniqueSheetName,
  usedSize,
  insertLines,
  type Axis,
  type Clip,
  type Rect,
  type Sheet,
  type Workbook,
} from '../lib/sheet/model';
import { createSaver, type SaveState } from '../lib/sheet/saver';
import { indexedDbKv as kv } from '../lib/sheet/store';
import { readXlsx, writeXlsx } from '../lib/sheet/xlsx';
import { dialog, download, h } from './dom';
import { createFindBar } from './find-bar';
import { filterDialog, helpDialog, menuDialog, sortDialog } from './sheet-dialogs';

const ROW_H = SIZE_LIMITS.row.def;
const HEAD_W = 52;
const UNDO_LIMIT = 100;
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
/** Rows read into a sheet from a table or file. */
export const MAX_SHEET_ROWS = 50_000;
/** Larger selections are formatted only where they hold something. */
const MAX_FORMAT_CELLS = 200_000;
const NO_ROWS: ReadonlySet<number> = new Set();
const FORMATS: [MessageKey, string, string?][] = [
  ['formatGeneral', ''],
  ['formatNumber', '0.00'],
  ['formatThousands', '#,##0'],
  ['formatCurrency', '"¥"#,##0;-"¥"#,##0'],
  ['formatPercent', '0%'],
  ['formatDate', 'yyyy-mm-dd', 'yyyy-mm-dd'],
  ['formatDate', 'yyyy/m/d', 'yyyy/m/d'],
  ['formatDateTime', 'yyyy-mm-dd hh:mm'],
  ['formatTime', 'h:mm'],
  ['formatText', TEXT_FORMAT],
];

export interface SheetHost {
  t(key: MessageKey, values?: Record<string, string | number>): string;
  announce(text: string, error?: boolean): void;
  confirm(key: MessageKey): Promise<boolean>;
  /** Tables that can be read into a sheet, as [key, label]. */
  tables(): [string, string][];
  loadTable(key: string): void;
  saveAsTable(sheetName: string, rows: CsvValue[][]): void;
}

export interface SheetView {
  element: HTMLElement;
  /** Redraws after the element was (re)attached or the language changed. */
  update(): void;
  addSheetFromRows(name: string, columns: string[], rows: CsvValue[][]): void;
}

interface Pos {
  r: number;
  c: number;
}

/** Sizes of the lines a resize touched, as [line, px]. */
type SizeSet = [number, number][];

/** Old and new values of the touched keys; `''` stands for a missing one. */
interface Diff {
  before: Record<string, string>;
  after: Record<string, string>;
}

type Entry =
  | { kind: 'cells'; sheet: string; cells: Diff; formats: Diff; at: Pos }
  | { kind: 'sizes'; sheet: string; axis: Axis; before: SizeSet; after: SizeSet; at: Pos }
  | { kind: 'book'; before: string; after: string };

const message = (e: unknown): string => (e instanceof Error ? e.message : String(e));
const safeFileName = (name: string): string => name.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_');
const baseName = (file: File): string => file.name.replace(/\.[^.]*$/, '');
const isXlsx = (file: File): boolean => /\.xlsx$/i.test(file.name);

export async function createSheetView(host: SheetHost): Promise<SheetView> {
  const { t } = host;
  const bookLabel = (n: number): string => t('bookDefault', { n });
  const opened = await openLibrary(kv, bookLabel);
  let meta: BookMeta = opened.book.meta;
  let wb: Workbook = opened.book.wb;
  let saveState: SaveState = opened.error ? 'failed' : 'saved';
  let calc = new Calc(wb);
  let anchor: Pos = { r: 0, c: 0 };
  let extent: Pos = { r: 0, c: 0 };
  let editing: 'enter' | 'edit' | null = null;
  let undoStack: Entry[] = [];
  let redoStack: Entry[] = [];
  let clipboard: { text: string; clip: Clip } | null = null;
  let scroll = { top: 0, left: 0 };
  /** A book is being switched, imported or restored. */
  let working = false;
  /** By sheet id. Kept in memory only: reloading or switching books shows every row again. */
  const filters = new Map<string, SheetFilter>();
  /** The toolbar shows everything on a narrow screen too. */
  let expanded = false;
  const coarsePointer = matchMedia('(pointer: coarse)').matches;

  const sheet = (): Sheet => wb.sheets[wb.active]!;
  const selection = (): Rect => ({
    top: Math.min(anchor.r, extent.r),
    left: Math.min(anchor.c, extent.c),
    bottom: Math.max(anchor.r, extent.r),
    right: Math.max(anchor.c, extent.c),
  });
  const address = (p: Pos): string => `${colName(p.c)}${p.r + 1}`;

  const hiddenRows = (): ReadonlySet<number> => filters.get(sheet().id)?.hidden ?? NO_ROWS;
  /** Whether any column is being filtered, even if no row happens to be hidden. */
  const filtering = (): boolean => !!filters.get(sheet().id)?.columns.size;

  const layouts: { row?: AxisLayout; col?: AxisLayout } = {};
  /** Rows hidden by a filter take no room. */
  const sizesShown = (axis: Axis): Record<number, number> => {
    const sizes = sizesOf(sheet(), axis);
    if (axis === 'col' || !hiddenRows().size) return sizes;
    const out = { ...sizes };
    for (const r of hiddenRows()) out[r] = 0;
    return out;
  };
  const layout = (axis: Axis): AxisLayout =>
    (layouts[axis] ??= axisLayout(SIZE_LIMITS[axis].def, sizesShown(axis)));
  /** To be called whenever the shown sheet or its sizes change. */
  const relayout = (): void => {
    delete layouts.row;
    delete layouts.col;
  };

  // --- elements ---

  const books = h('div', { class: 'toolbar sheet-books' });
  const saveEl = h('span');
  const retryButton = h('button', { type: 'button', onclick: () => void saver.flush() });
  const tools = h('div', { class: 'toolbar sheet-tools' });
  const addressBox = h('output', { class: 'sheet-address', 'aria-live': 'off' });
  const formulaBar = h('input', {
    class: 'sheet-formula',
    'data-key': 'sheet-formula',
    spellcheck: 'false',
    autocomplete: 'off',
  });
  const cornerEl = h('div', { class: 'sheet-corner' });
  const colHeads = h('div', { class: 'sheet-heads' });
  const colHeadBox = h('div', { class: 'sheet-colheads' }, colHeads);
  const rowHeads = h('div', { class: 'sheet-heads' });
  const rowHeadBox = h('div', { class: 'sheet-rowheads' }, rowHeads);
  const lineLayer = h('div', { class: 'sheet-lines' });
  const cellLayer = h('div', { class: 'sheet-cells' });
  const selectionEl = h('div', { class: 'sheet-selection' });
  const activeEl = h('div', { class: 'sheet-active' });
  const sink = h('textarea', {
    class: 'sheet-input',
    'data-key': 'sheet-cell',
    rows: 1,
    spellcheck: 'false',
    autocomplete: 'off',
    autocapitalize: 'off',
  });
  const sizer = h('div', { class: 'sheet-sizer' }, lineLayer, cellLayer, selectionEl, activeEl, sink);
  const body = h('div', { class: 'sheet-body' }, sizer);
  const grid = h(
    'div',
    { class: 'sheet-grid', role: 'grid', style: `--row-h:${ROW_H}px;--head-w:${HEAD_W}px` },
    cornerEl,
    colHeadBox,
    rowHeadBox,
    body,
  );
  // Giving the grid the focus must not open the on-screen keyboard.
  if (coarsePointer) sink.inputMode = 'none';
  const tabs = h('div', { class: 'sheet-tabs' });
  const filterText = h('span');
  const filterClear = h('button', { type: 'button', onclick: () => toggleFilter() });
  const filterBar = h('div', { class: 'toolbar sheet-filter-bar', hidden: true }, filterText, filterClear);

  const sheetIndexes = (all: boolean): number[] => (all ? wb.sheets.map((_, i) => i) : [wb.active]);
  const findBar = createFindBar({
    t,
    matches: (options, all) =>
      findMatches(wb, options, sheetIndexes(all), (i, r) => !!filters.get(wb.sheets[i]!.id)?.hidden.has(r)),
    current: () => ({ sheet: wb.active, row: anchor.r, col: anchor.c }),
    show: (match) => goTo(match),
    replace: (options, replacement, matches) => {
      const { changes, skipped } = planReplace(wb, options, replacement, matches);
      if (changes.length) {
        // One sheet is undone cell by cell, several as a whole workbook.
        if (changes.every((c) => c.sheet === wb.active)) writeCells(() => applyReplace(wb, changes));
        else book(() => applyReplace(wb, changes));
      }
      return { replaced: changes.length, skipped };
    },
    filtered: (all) => sheetIndexes(all).some((i) => !!filters.get(wb.sheets[i]!.id)?.hidden.size),
    announce: (text) => host.announce(text),
    closed: () => {
      focusGrid();
      paint();
    },
  });
  // Text still in the editor is stored before it can be searched or replaced.
  findBar.element.addEventListener('focusin', () => commit());

  const element = h(
    'section',
    { class: 'sheet' },
    books,
    tools,
    findBar.element,
    h('div', { class: 'sheet-bar' }, addressBox, formulaBar),
    filterBar,
    grid,
    tabs,
  );

  const formatSelect = h('select', {
    'data-key': 'sheet-format',
    onchange: () => applyFormat(formatSelect.value),
  });

  /** Shows the format of the active cell, including one that is not in the list. */
  function syncFormat(): void {
    const code = getFormat(sheet(), anchor.r, anchor.c);
    formatSelect.querySelector('[data-custom]')?.remove();
    if (!FORMATS.some(([, value]) => value === code)) {
      formatSelect.append(h('option', { value: code, 'data-custom': true }, code));
    }
    formatSelect.value = code;
  }

  // --- drawing ---

  function paint(): void {
    const s = sheet();
    const rows = layout('row');
    const cols = layout('col');
    const width = cols.offset(s.cols);
    const height = rows.offset(s.rows);
    sizer.style.width = `${width}px`;
    sizer.style.height = `${height}px`;
    colHeads.style.width = `${width + 40}px`;
    rowHeads.style.height = `${height + 40}px`;
    const { scrollTop, scrollLeft, clientHeight, clientWidth } = body;
    colHeads.style.transform = `translateX(${-scrollLeft}px)`;
    rowHeads.style.transform = `translateY(${-scrollTop}px)`;
    const r0 = Math.max(0, rows.indexAt(scrollTop, s.rows) - 4);
    const r1 = Math.min(s.rows - 1, rows.indexAt(scrollTop + (clientHeight || 600), s.rows) + 4);
    const c0 = Math.max(0, cols.indexAt(scrollLeft, s.cols) - 2);
    const c1 = Math.min(s.cols - 1, cols.indexAt(scrollLeft + (clientWidth || 1200), s.cols) + 2);
    const sel = selection();
    const filter = filters.get(s.id);

    const cells: HTMLElement[] = [];
    for (let r = r0; r <= r1; r++) {
      if (!rows.size(r)) continue;
      for (let c = c0; c <= c1; c++) {
        if (getRaw(s, r, c) === '') continue;
        const v = calc.value(wb.active, r, c);
        const kind = typeof v === 'number' ? 'num' : typeof v === 'boolean' ? 'bool' : v instanceof CellError ? 'err' : 'text';
        const text = calc.shown(wb.active, r, c);
        const style =
          `top:${rows.offset(r)}px;left:${cols.offset(c)}px;width:${cols.size(c)}px;` +
          `height:${rows.size(r)}px;line-height:${rows.size(r)}px`;
        // About 8px per character: longer text is probably cut off.
        const title = text.length * 8 > cols.size(c) ? text : undefined;
        cells.push(h('div', { class: `sheet-cell ${kind}`, style, title }, text));
      }
    }
    // The heading row of a filtered table carries a button for each column.
    if (filter && filter.rect.top >= r0 && filter.rect.top <= r1) {
      const top = rows.offset(filter.rect.top) + 2;
      for (let c = Math.max(c0, filter.rect.left); c <= Math.min(c1, filter.rect.right); c++) {
        const on = filter.columns.has(c);
        const label = t('filterColumnTitle', { col: colName(c) });
        cells.push(
          h(
            'button',
            {
              type: 'button',
              class: on ? 'sheet-filter-button on' : 'sheet-filter-button',
              style: `top:${top}px;left:${cols.offset(c + 1) - 23}px`,
              'data-filter': c,
              'aria-label': label,
              'aria-pressed': String(on),
              title: label,
              tabindex: '-1',
            },
            on ? '▼' : '▽',
          ),
        );
      }
    }
    cellLayer.replaceChildren(...cells);

    filterBar.hidden = !filtering();
    if (filter && filtering()) {
      const total = filter.rect.bottom - filter.rect.top;
      filterText.textContent = t('filterStatus', { shown: total - filter.hidden.size, total });
      filterClear.textContent = t('filterOff');
    }

    const lineEls: HTMLElement[] = [];
    const heads: HTMLElement[] = [];
    for (let c = c0; c <= c1; c++) {
      const on = c >= sel.left && c <= sel.right;
      lineEls.push(h('div', { class: 'v', style: `left:${cols.offset(c + 1) - 1}px` }));
      heads.push(
        h(
          'div',
          { class: on ? 'on' : '', style: `left:${cols.offset(c)}px;width:${cols.size(c)}px`, 'data-col': c },
          colName(c),
          h(
            'button',
            {
              type: 'button',
              class: 'sheet-menu',
              'data-menu': c,
              'aria-label': t('columnMenu', { col: colName(c) }),
              title: t('columnMenu', { col: colName(c) }),
              tabindex: '-1',
            },
            '▾',
          ),
          h('span', { class: 'sheet-resize', title: t('resizeColumn'), 'data-resize': c }),
        ),
      );
    }
    colHeads.replaceChildren(...heads);
    const rowsOut: HTMLElement[] = [];
    for (let r = r0; r <= r1; r++) {
      if (!rows.size(r)) continue;
      const on = r >= sel.top && r <= sel.bottom;
      const filtered = filtering() && r > filter!.rect.top && r <= filter!.rect.bottom;
      lineEls.push(h('div', { class: 'h', style: `top:${rows.offset(r + 1) - 1}px` }));
      rowsOut.push(
        h(
          'div',
          {
            class: `${on ? 'on' : ''}${filtered ? ' filtered' : ''}`,
            style: `top:${rows.offset(r)}px;height:${rows.size(r)}px`,
            'data-row': r,
          },
          String(r + 1),
          h('span', { class: 'sheet-resize', title: t('resizeRow'), 'data-resize': r }),
        ),
      );
    }
    rowHeads.replaceChildren(...rowsOut);
    lineLayer.replaceChildren(...lineEls);

    place(selectionEl, sel);
    selectionEl.hidden = sel.top === sel.bottom && sel.left === sel.right;
    place(activeEl, { top: anchor.r, left: anchor.c, bottom: anchor.r, right: anchor.c });
    sink.style.top = `${rows.offset(anchor.r)}px`;
    sink.style.left = `${cols.offset(anchor.c)}px`;
    if (!editing) {
      sink.style.width = `${cols.size(anchor.c)}px`;
      sink.style.height = `${rows.size(anchor.r)}px`;
    }
    addressBox.textContent =
      sel.top === sel.bottom && sel.left === sel.right
        ? address(anchor)
        : `${address({ r: sel.top, c: sel.left })}:${address({ r: sel.bottom, c: sel.right })}`;
    if (document.activeElement !== formulaBar) formulaBar.value = editing ? sink.value : editText(s, anchor.r, anchor.c);
    grid.setAttribute('aria-rowcount', String(s.rows));
    grid.setAttribute('aria-colcount', String(s.cols));
    sink.setAttribute('aria-label', `${address(anchor)} ${calc.shown(wb.active, anchor.r, anchor.c)}`);
    syncFormat();
  }

  function place(el: HTMLElement, rect: Rect): void {
    const rows = layout('row');
    const cols = layout('col');
    el.style.top = `${rows.offset(rect.top)}px`;
    el.style.left = `${cols.offset(rect.left)}px`;
    el.style.width = `${cols.offset(rect.right + 1) - cols.offset(rect.left)}px`;
    el.style.height = `${rows.offset(rect.bottom + 1) - rows.offset(rect.top)}px`;
  }

  let frame = 0;
  const schedulePaint = (): void => {
    if (!frame) {
      frame = requestAnimationFrame(() => {
        frame = 0;
        paint();
      });
    }
  };

  body.addEventListener('scroll', () => {
    scroll = { top: body.scrollTop, left: body.scrollLeft };
    schedulePaint();
  });
  new ResizeObserver(schedulePaint).observe(body);

  function reveal(p: Pos): void {
    const top = layout('row').offset(p.r);
    const left = layout('col').offset(p.c);
    const bottom = top + layout('row').size(p.r);
    const right = left + layout('col').size(p.c);
    // A line larger than the view is shown from its start.
    if (top < body.scrollTop) body.scrollTop = top;
    else if (bottom > body.scrollTop + body.clientHeight) body.scrollTop = Math.min(top, bottom - body.clientHeight);
    if (left < body.scrollLeft) body.scrollLeft = left;
    else if (right > body.scrollLeft + body.clientWidth) body.scrollLeft = Math.min(left, right - body.clientWidth);
  }

  const button = (label: MessageKey, onclick: () => void, extra: Record<string, string | boolean> = {}): HTMLButtonElement =>
    h('button', { type: 'button', 'data-key': `sheet:${label}`, onclick, ...extra }, t(label));

  function filePicker(label: MessageKey, accept: string, picked: (file: File) => void): HTMLElement {
    const input = h('input', {
      type: 'file',
      class: 'sr-only',
      accept,
      'data-key': `sheet:${label}`,
      onchange: () => {
        const file = input.files?.[0];
        input.value = '';
        if (file) picked(file);
      },
    });
    return h('label', { class: 'button' }, t(label), input);
  }

  /** Updated in place, so a finished save does not rebuild the toolbars. */
  function drawSave(): void {
    saveEl.className = `sheet-save ${saveState}`;
    saveEl.textContent = t(saveState === 'saved' ? 'saved' : saveState === 'failed' ? 'saveFailed' : 'saving');
    retryButton.textContent = t('retrySave');
    retryButton.hidden = !(saveState === 'failed' && saver.dirty());
  }

  /** Marks a control that a narrow screen keeps behind "More". */
  const more = <T extends HTMLElement>(el: T): T => {
    el.classList.add('sheet-more');
    return el;
  };

  function drawBooks(): void {
    books.replaceChildren(
      h('strong', { class: 'sheet-book-name', title: t('book') }, meta.name),
      more(button('newBook', () => void newBook())),
      button('openBook', () => void chooseBook()),
      more(button('renameBook', () => void renameBook())),
      more(button('duplicateBook', () => void duplicateBook())),
      more(button('deleteBook', () => void removeBook())),
      more(button('exportBackup', () => void exportBackup())),
      more(filePicker('restoreBackup', '.json,application/json', (file) => void restoreBackup(file))),
      saveEl,
      retryButton,
    );
    drawSave();
  }

  function drawTools(): void {
    const s = sheet();
    const sheetFiles = `.csv,.xlsx,text/csv,${XLSX_TYPE}`;
    const tables = host.tables();
    const picker = h(
      'select',
      { 'aria-label': t('table'), 'data-key': 'sheet-table' },
      ...tables.map(([value, label]) => h('option', { value }, label)),
    );
    formatSelect.setAttribute('aria-label', t('numberFormat'));
    formatSelect.title = t('numberFormat');
    formatSelect.replaceChildren(
      ...FORMATS.map(([label, value, hint]) => h('option', { value }, hint ? `${t(label)} (${hint})` : t(label))),
    );
    syncFormat();
    const decimals = (delta: 1 | -1, label: MessageKey, text: string): HTMLButtonElement =>
      h(
        'button',
        {
          type: 'button',
          'data-key': `sheet:${label}`,
          title: t(label),
          'aria-label': t(label),
          onclick: () => changeDecimals(delta),
        },
        text,
      );
    // Exports always hold every row; say so while some are hidden.
    const hiding = (sheets: Sheet[]): boolean => sheets.some((x) => !!filters.get(x.id)?.hidden.size);
    const exportHint = (sheets: Sheet[]): Record<string, string> =>
      hiding(sheets) ? { title: t('exportAllRows') } : {};
    const exported = (sheets: Sheet[]): void => {
      if (hiding(sheets)) host.announce(t('exportedAllRows'));
    };
    const labelled = (label: MessageKey, text: string, onclick: () => void): HTMLButtonElement =>
      h(
        'button',
        { type: 'button', 'data-key': `sheet:${label}`, title: t(label), 'aria-label': t(label), onclick },
        text,
      );
    const toggle = h(
      'button',
      {
        type: 'button',
        class: 'sheet-more-toggle',
        'data-key': 'sheet:more',
        'aria-expanded': String(expanded),
        onclick: () => {
          expanded = !expanded;
          element.classList.toggle('sheet-expanded', expanded);
          drawTools();
          tools.querySelector<HTMLElement>('.sheet-more-toggle')?.focus();
        },
      },
      t('more'),
    );
    tools.replaceChildren(
      button('undo', undo, { disabled: !undoStack.length, title: 'Ctrl+Z' }),
      button('redo', redo, { disabled: !redoStack.length, title: 'Ctrl+Y' }),
      button('find', () => findBar.open(false), { title: 'Ctrl+F' }),
      button('sortData', () => void sortRows()),
      button(filters.has(s.id) ? 'filterOff' : 'filterOn', () => toggleFilter(), {
        'aria-pressed': String(filters.has(s.id)),
      }),
      labelled('shortcuts', '?', () => helpDialog(t)),
      toggle,
      more(formatSelect),
      more(decimals(-1, 'lessDecimals', '.0←')),
      more(decimals(1, 'moreDecimals', '.00→')),
      more(button('insertRow', () => lines('row', 'insert'))),
      more(button('deleteRow', () => lines('row', 'delete'))),
      more(button('insertCol', () => lines('col', 'insert'))),
      more(button('deleteCol', () => lines('col', 'delete'))),
      more(filePicker('openSheetFile', sheetFiles, (file) => void importFile(file))),
      more(filePicker('openAsNewBook', sheetFiles, (file) => void importAsBook(file))),
      more(
        button(
          'exportCsv',
          () => {
            commit();
            const rows = computedRows(wb, wb.active, undefined, true);
            download(`${s.name}.csv`, toCsvFile(rows), 'text/csv;charset=utf-8');
            exported([sheet()]);
          },
          exportHint([s]),
        ),
      ),
      more(
        button(
          'exportXlsx',
          () => {
            commit();
            download(`${safeFileName(meta.name)}.xlsx`, writeXlsx(wb), XLSX_TYPE);
            exported(wb.sheets);
          },
          exportHint(wb.sheets),
        ),
      ),
      ...(tables.length ? [more(picker), more(button('fromTable', () => host.loadTable(picker.value)))] : []),
      more(button('toTable', () => void toTable())),
    );
  }

  function drawTabs(): void {
    tabs.replaceChildren(
      ...wb.sheets.map((s, i) =>
        h(
          'button',
          {
            type: 'button',
            class: i === wb.active ? 'on' : '',
            'aria-pressed': String(i === wb.active),
            'data-key': `sheet-tab:${i}`,
            onclick: () => switchSheet(i),
            ondblclick: () => void rename(i),
          },
          s.name,
        ),
      ),
      h(
        'button',
        {
          type: 'button',
          'aria-label': t('addSheet'),
          title: t('addSheet'),
          onclick: () => {
            commit();
            book(() => addSheet(wb));
            anchor = extent = { r: 0, c: 0 };
            paint();
            focusGrid();
          },
        },
        '+',
      ),
      h('button', { type: 'button', onclick: () => void rename(wb.active) }, t('renameSheet')),
      h(
        'button',
        { type: 'button', disabled: wb.sheets.length <= 1, onclick: () => void removeSheet() },
        t('deleteSheet'),
      ),
    );
    tabs.setAttribute('aria-label', t('sheets'));
  }

  function drawAll(): void {
    drawBooks();
    drawTools();
    drawTabs();
    paint();
    findBar.refresh();
  }

  // --- saving ---

  const saver = createSaver(
    () => saveBook(kv, { meta, wb }),
    (state, error) => {
      saveState = state;
      if (state === 'failed') host.announce(`${t('saveFailed')}: ${message(error)}`, true);
      drawSave();
    },
  );

  const flush = (): void => void saver.flush();
  addEventListener('pagehide', flush);
  document.addEventListener('visibilitychange', () => document.visibilityState === 'hidden' && flush());
  addEventListener('beforeunload', (e) => {
    const typing = !!editing && sink.value !== editText(sheet(), anchor.r, anchor.c);
    if (!typing && !saver.dirty()) return;
    flush();
    e.preventDefault();
    e.returnValue = true;
  });

  /** Ctrl+S: stores now, including what is being typed. */
  async function saveNow(): Promise<void> {
    commit();
    // A book that could not be stored at start has no pending change yet.
    if (saveState === 'failed') saver.touch();
    if (await saver.flush()) host.announce(t('saved'));
  }

  // These work wherever the focus is while the sheet is shown.
  document.addEventListener('keydown', (e) => {
    if (!element.isConnected || e.defaultPrevented || e.isComposing || e.keyCode === 229) return;
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey) return;
    const pressed = e.key.toLowerCase();
    if (pressed !== 's' && pressed !== 'f' && pressed !== 'h') return;
    // On a Mac, Ctrl+F and Ctrl+H move the caret in a text field.
    const caret = !e.metaKey && /Mac/.test(navigator.platform) && !!editing && pressed !== 's';
    if (caret) return;
    e.preventDefault();
    // No browser dialog over an open one, and nothing while a book is being switched.
    if (working || document.querySelector('dialog[open]')) return;
    if (pressed === 's') void saveNow();
    else {
      commit();
      findBar.open(pressed === 'h');
    }
  });

  // --- books ---

  /** One book operation at a time, with the sheet closed to input meanwhile. */
  async function operate(work: () => Promise<void>): Promise<void> {
    if (working) return;
    working = true;
    element.inert = true;
    try {
      await work();
    } catch (e) {
      host.announce(message(e), true);
    } finally {
      working = false;
      element.inert = false;
    }
  }

  /** Stores everything typed so far, or throws. */
  async function saveAll(): Promise<void> {
    commit();
    if (!(await saver.flush())) throw new Error(t('switchBlocked'));
  }

  function show(next: Book): void {
    stopEdit();
    meta = next.meta;
    wb = next.wb;
    undoStack = [];
    redoStack = [];
    // A duplicated book has the same sheet ids: its filters must not carry over.
    filters.clear();
    anchor = extent = { r: 0, c: 0 };
    scroll = { top: 0, left: 0 };
    calc = new Calc(wb);
    relayout();
    body.scrollTop = body.scrollLeft = 0;
    drawAll();
  }

  /** Saves the current book before and after preparing the next one, then shows that. */
  const switchTo = (prepare: () => Promise<Book>): Promise<void> =>
    operate(async () => {
      await saveAll();
      const next = await prepare();
      // Anything changed while the next book was being prepared.
      await saveAll();
      show(next);
      await setLastBook(kv, next.meta.id);
    });

  const bookNames = async (): Promise<string[]> => (await listBooks(kv)).map((m) => m.name);
  const create = async (added: NewBook): Promise<Book> => (await addBooks(kv, [added]))[0]!;

  const newBook = (): Promise<void> =>
    switchTo(async () => {
      const name = nextBookName(await bookNames(), bookLabel);
      return create({ name, wb: makeBook(name).wb });
    });

  const duplicateBook = (): Promise<void> =>
    switchTo(() => create({ name: t('bookCopy', { name: meta.name }), wb: structuredClone(wb) }));

  async function chooseBook(): Promise<void> {
    commit();
    let list: BookMeta[];
    const broken = new Set<string>();
    try {
      await saver.flush();
      list = await listBooks(kv);
      for (const m of list) {
        // A read that fails says nothing about the book, so it is not offered for removal.
        if (m.id !== meta.id && (await isBroken(kv, m.id).catch(() => false))) broken.add(m.id);
      }
    } catch (e) {
      host.announce(message(e), true);
      return;
    }
    const locale = document.documentElement.lang;
    const choice: { open: string; remove?: BookMeta } = { open: meta.id };
    const items = list.map((m) => {
      const updated = t('bookUpdated', { date: new Date(m.updatedAt).toLocaleString(locale) });
      if (broken.has(m.id)) {
        return h(
          'li',
          { class: 'broken' },
          h('span', {}, m.name, h('small', {}, `${t('bookBroken')} · ${updated}`)),
          h(
            'button',
            {
              type: 'button',
              onclick: (event) => {
                choice.remove = m;
                (event.currentTarget as HTMLElement).closest('dialog')!.close();
              },
            },
            t('removeFromList'),
          ),
        );
      }
      return h(
        'li',
        {},
        h(
          'button',
          {
            type: 'button',
            'aria-current': m.id === meta.id ? 'true' : undefined,
            onclick: (event) => {
              choice.open = m.id;
              (event.currentTarget as HTMLElement).closest('dialog')!.close();
            },
          },
          h('span', {}, m.name),
          h('small', {}, m.id === meta.id ? `${t('bookCurrent')} · ${updated}` : updated),
        ),
      );
    });
    await dialog(t('openBook'), [h('ul', { class: 'book-list' }, ...items)], t('close'), null);
    if (choice.remove) {
      await removeBroken(choice.remove);
      return;
    }
    if (choice.open === meta.id) return;
    const name = list.find((m) => m.id === choice.open)!.name;
    await switchTo(async () => {
      const next = await loadBook(kv, choice.open);
      if (!next) throw new Error(t('bookUnreadable', { names: name }));
      return next;
    });
    focusGrid();
  }

  async function removeBroken(book: BookMeta): Promise<void> {
    const title = t('confirmDeleteBroken', { name: book.name });
    if (!(await dialog(title, [], t('remove'), t('cancel')))) return;
    await operate(async () => {
      if (!(await deleteBrokenBook(kv, book.id))) throw new Error(t('brokenKept'));
      host.announce(t('done'));
    });
    await chooseBook();
  }

  async function renameBook(): Promise<void> {
    commit();
    const input = h('input', { 'aria-label': t('bookName'), maxlength: MAX_BOOK_NAME });
    input.value = meta.name;
    const label = h('label', {}, t('bookName'), h('br'), input);
    const done = dialog(t('renameBook'), [label], t('ok'), t('cancel'));
    input.select();
    if (!(await done)) return;
    const name = input.value.trim();
    if (name === meta.name) return;
    await operate(async () => {
      if (!name) throw new Error(t('bookNameEmpty'));
      const others = (await listBooks(kv)).filter((m) => m.id !== meta.id).map((m) => m.name);
      if (uniqueBookName(others, name) !== name) throw new Error(t('bookNameDuplicate'));
      meta.name = name;
      meta.updatedAt = Date.now();
      saver.touch();
      drawBooks();
      await saver.flush();
    });
  }

  async function removeBook(): Promise<void> {
    commit();
    const title = t('confirmDeleteBook', { name: meta.name });
    if (!(await dialog(title, [], t('remove'), t('cancel')))) return;
    await operate(async () => {
      const doomed = meta.id;
      const unsaved = saver.dirty();
      // A save still running would bring the deleted book back.
      await saver.discard();
      let next: Book | null = null;
      try {
        const others = (await listBooks(kv)).filter((m) => m.id !== doomed);
        for (const m of others) {
          next = await loadBook(kv, m.id);
          if (next) break;
        }
        const names = others.map((m) => m.name);
        const replacement = next ? undefined : makeBook(nextBookName(names, bookLabel));
        await deleteBook(kv, doomed, replacement);
        next ??= replacement!;
      } catch (e) {
        if (unsaved) saver.touch();
        throw e;
      }
      show(next);
      await setLastBook(kv, next.meta.id);
    });
  }

  async function exportBackup(): Promise<void> {
    commit();
    await operate(async () => {
      await saver.flush();
      const entry = ({ meta: m, wb: w }: Book): Required<NewBook> => ({
        name: m.name,
        createdAt: m.createdAt,
        updatedAt: m.updatedAt,
        wb: w,
      });
      // The open book is taken from memory, which is newer if saving failed.
      const out = [entry({ meta, wb })];
      const skipped: string[] = [];
      let failure: unknown = null;
      try {
        for (const m of await listBooks(kv)) {
          if (m.id === meta.id) continue;
          const stored = await loadBook(kv, m.id).catch(() => null);
          if (stored) out.push(entry(stored));
          else skipped.push(m.name);
        }
      } catch (e) {
        failure = e;
      }
      download(backupFileName(), writeBackup(out), 'application/json');
      if (failure) host.announce(message(failure), true);
      else if (skipped.length) host.announce(t('backupSkipped', { names: skipped.join(', ') }), true);
      else host.announce(t('done'));
    });
  }

  /** Adds the books of a backup next to the existing ones; the open book stays open. */
  const restoreBackup = (file: File): Promise<void> =>
    operate(async () => {
      let restored: Required<NewBook>[];
      try {
        restored = parseBackup(await file.text());
      } catch (e) {
        throw new Error(`${t('backupInvalid')} (${message(e)})`);
      }
      // The open book must be listed first, so that restored names avoid it.
      await saveAll();
      await addBooks(kv, restored);
      host.announce(t('restored', { n: restored.length }));
    });

  // --- changes ---

  function changed(): void {
    calc = new Calc(wb);
    relayout();
    meta.updatedAt = Date.now();
    saver.touch();
    drawAll();
  }

  function record(entry: Entry): void {
    undoStack.push(entry);
    if (undoStack.length > UNDO_LIMIT) undoStack.shift();
    redoStack = [];
  }

  /** Records the old value of every key a write touches. */
  function track(entries: Record<string, string>): { proxy: Record<string, string>; diff: () => Diff } {
    const before: Record<string, string> = {};
    const touch = (k: string | symbol): void => {
      if (typeof k === 'string' && !(k in before)) before[k] = entries[k] ?? '';
    };
    const proxy = new Proxy(entries, {
      set: (target, k, value: string) => {
        touch(k);
        return Reflect.set(target, k, value);
      },
      deleteProperty: (target, k) => {
        touch(k);
        return Reflect.deleteProperty(target, k);
      },
    });
    const diff = (): Diff => {
      const after: Record<string, string> = {};
      for (const k of Object.keys(before)) {
        if (before[k] === (entries[k] ?? '')) delete before[k];
        else after[k] = entries[k] ?? '';
      }
      return { before, after };
    };
    return { proxy, diff };
  }

  /** Writes cells and formats of the active sheet as one undoable step. */
  function writeCells<T>(write: (s: Sheet) => T): T {
    const s = sheet();
    const cells = s.cells;
    const formats = s.formats ?? {};
    const trackedCells = track(cells);
    const trackedFormats = track(formats);
    s.cells = trackedCells.proxy;
    s.formats = trackedFormats.proxy;
    let result: T;
    try {
      result = write(s);
    } finally {
      s.cells = cells;
      if (Object.keys(formats).length) s.formats = formats;
      else delete s.formats;
    }
    const entry = {
      kind: 'cells' as const,
      sheet: s.id,
      cells: trackedCells.diff(),
      formats: trackedFormats.diff(),
      at: { ...anchor },
    };
    if (Object.keys(entry.cells.after).length || Object.keys(entry.formats.after).length) {
      record(entry);
      changed();
    } else {
      paint();
    }
    return result;
  }

  /** Stores typed text, unless it is what the cell already offered for editing. */
  function enter(at: Pos, value: string): void {
    writeCells((s) => {
      if (value !== editText(s, at.r, at.c)) enterValue(s, at.r, at.c, value);
    });
  }

  function applyFormat(code: string): void {
    commit();
    const sel = selection();
    const s = sheet();
    const large = (sel.bottom - sel.top + 1) * (sel.right - sel.left + 1) > MAX_FORMAT_CELLS;
    writeCells((target) => {
      const hidden = hiddenRows();
      if (!large) {
        for (let r = sel.top; r <= sel.bottom; r++) {
          if (hidden.has(r)) continue;
          for (let c = sel.left; c <= sel.right; c++) setFormat(target, r, c, code);
        }
        return;
      }
      for (const k of new Set([...Object.keys(s.cells), ...Object.keys(s.formats ?? {})])) {
        const [r, c] = parseKey(k);
        const inside = r >= sel.top && r <= sel.bottom && c >= sel.left && c <= sel.right;
        if (inside && !hidden.has(r)) setFormat(target, r, c, code);
      }
    });
    if (large) host.announce(t('formatLimited'));
    focusGrid();
  }

  /** The new format of the active cell goes to the whole selection, as in Excel. */
  function changeDecimals(delta: 1 | -1): void {
    commit();
    const value = calc.value(wb.active, anchor.r, anchor.c);
    const next = adjustDecimals(getFormat(sheet(), anchor.r, anchor.c), delta, typeof value === 'number' ? value : 0);
    if (next !== null) applyFormat(next);
  }

  /** Structural changes are undone by restoring the whole workbook. */
  function book(change: () => void): void {
    const before = JSON.stringify(wb);
    change();
    record({ kind: 'book', before, after: JSON.stringify(wb) });
    relayout();
    anchor = clampPos(anchor);
    extent = clampPos(extent);
    changed();
  }

  function apply(entry: Entry, direction: 'before' | 'after'): void {
    if (entry.kind === 'book') {
      wb = JSON.parse(entry[direction]) as Workbook;
      // Rows may have moved under the filters.
      filters.clear();
    } else {
      const index = wb.sheets.findIndex((s) => s.id === entry.sheet);
      if (index < 0) return;
      wb.active = index;
      const target = wb.sheets[index]!;
      if (entry.kind === 'sizes') {
        for (const [line, px] of entry[direction]) setSize(target, entry.axis, line, px);
      } else {
        for (const [k, raw] of Object.entries(entry.cells[direction])) setRaw(target, ...parseKey(k), raw);
        for (const [k, code] of Object.entries(entry.formats[direction])) setFormat(target, ...parseKey(k), code);
      }
      anchor = extent = { ...entry.at };
    }
    relayout();
    anchor = clampPos(anchor);
    extent = clampPos(extent);
    changed();
    if (entry.kind === 'cells' && filtering()) refilter();
  }

  function undo(): void {
    const entry = undoStack.pop();
    if (!entry) return;
    apply(entry, 'before');
    redoStack.push(entry);
    drawTools();
  }

  function redo(): void {
    const entry = redoStack.pop();
    if (!entry) return;
    apply(entry, 'after');
    undoStack.push(entry);
    drawTools();
  }

  /** Inside the sheet and not on a hidden row. */
  const clampPos = (p: Pos): Pos => {
    const hidden = hiddenRows();
    let r = Math.max(0, Math.min(p.r, sheet().rows - 1));
    if (hidden.has(r)) {
      let below = r;
      while (hidden.has(below)) below++;
      // The heading above a filtered table is never hidden.
      if (below < sheet().rows) r = below;
      else while (hidden.has(r)) r--;
    }
    return { r, c: Math.max(0, Math.min(p.c, sheet().cols - 1)) };
  };

  function lines(axis: Axis, action: 'insert' | 'delete'): void {
    if (filtering()) {
      host.announce(t('filterBlocked'), true);
      return;
    }
    // The heading buttons would no longer be on their table.
    filters.delete(sheet().id);
    const sel = selection();
    const index = axis === 'row' ? sel.top : sel.left;
    const count = axis === 'row' ? sel.bottom - sel.top + 1 : sel.right - sel.left + 1;
    book(() => (action === 'insert' ? insertLines : deleteLines)(wb, sheet(), axis, index, count));
    focusGrid();
  }

  function switchSheet(index: number): void {
    commit();
    wb.active = index;
    relayout();
    anchor = extent = { r: 0, c: 0 };
    body.scrollTop = body.scrollLeft = 0;
    saver.touch();
    drawAll();
    focusGrid();
  }

  async function rename(index: number): Promise<void> {
    const input = h('input', { 'aria-label': t('sheetName'), maxlength: 31 });
    input.value = wb.sheets[index]!.name;
    const label = h('label', {}, t('sheetName'), h('br'), input);
    const done = dialog(t('renameSheet'), [label], t('ok'), t('cancel'));
    input.select();
    if (!(await done)) return;
    const name = input.value.trim();
    if (name === wb.sheets[index]!.name) return;
    const problem = checkSheetName(wb, name, index);
    if (problem) {
      host.announce(t(problem === 'empty' ? 'nameEmpty' : problem === 'invalid' ? 'nameInvalid' : 'nameDuplicate'), true);
      return;
    }
    book(() => renameSheet(wb, index, name));
  }

  async function removeSheet(): Promise<void> {
    if (wb.sheets.length <= 1 || !(await host.confirm('confirmDeleteSheet'))) return;
    book(() => deleteSheet(wb, wb.active));
  }

  async function toTable(): Promise<void> {
    commit();
    const sel = selection();
    const single = sel.top === sel.bottom && sel.left === sel.right;
    const rows = computedRows(wb, wb.active, single ? undefined : sel);
    if (!rows.length || !rows[0]!.length) {
      host.announce(t('nothingToSave'), true);
      return;
    }
    if (!(await host.confirm(filtering() ? 'confirmToTableFiltered' : 'confirmToTable'))) return;
    host.saveAsTable(sheet().name, rows);
  }

  // --- sorting and filtering ---

  /** From a column menu the whole table is sorted by that column, otherwise the selection. */
  async function sortRows(column?: number, descending = false): Promise<void> {
    commit();
    if (filtering()) {
      host.announce(t('filterBlocked'), true);
      return;
    }
    const table = column === undefined ? null : columnTable(sheet(), anchor.r, column);
    const scope = column === undefined ? sortScope(sheet(), selection()) : table && { rect: table, wider: null };
    if (!scope || (column !== undefined && (column < scope.rect.left || column > scope.rect.right))) {
      host.announce(t('nothingToSave'), true);
      return;
    }
    const { rect, wider } = scope;
    const columns: [number, string][] = [];
    for (let c = rect.left; c <= rect.right; c++) {
      const heading = calc.shown(wb.active, rect.top, c);
      columns.push([c, heading ? `${colName(c)}: ${heading.slice(0, 40)}` : colName(c)]);
    }
    const answer = await sortDialog(t, {
      range: `${address({ r: rect.top, c: rect.left })}:${address({ r: rect.bottom, c: rect.right })}`,
      columns,
      column: column ?? (anchor.c >= rect.left && anchor.c <= rect.right ? anchor.c : rect.left),
      descending,
      expandable: !!wider,
    });
    if (answer) {
      const area = answer.expand && wider ? wider : rect;
      writeCells(() => sortRange(wb, wb.active, area, answer.column, answer));
    }
    focusGrid();
  }

  /** Decides which rows to hide from what the cells show now; later edits do not hide rows. */
  function applyFilter(): void {
    const filter = filters.get(sheet().id);
    if (!filter) return;
    filter.rect = growTable(sheet(), filter.rect);
    filter.hidden = filteredRows(filter.rect, filter.columns, (r, c) => calc.shown(wb.active, r, c));
  }

  function refilter(): void {
    applyFilter();
    relayout();
    anchor = extent = clampPos(anchor);
    drawTools();
    paint();
    reveal(anchor);
    findBar.refresh();
  }

  function toggleFilter(): void {
    commit();
    const id = sheet().id;
    if (!filters.delete(id)) {
      const table = tableAt(sheet(), { row: anchor.r, col: anchor.c });
      if (!table) {
        host.announce(t('nothingToSave'), true);
        return;
      }
      filters.set(id, { rect: table, columns: new Map(), hidden: new Set() });
    }
    refilter();
    focusGrid();
  }

  async function filterColumn(col: number): Promise<void> {
    commit();
    const id = sheet().id;
    const current = filters.get(id);
    const table = current ? growTable(sheet(), current.rect) : columnTable(sheet(), anchor.r, col);
    if (!table || col < table.left || col > table.right) {
      host.announce(t('nothingToSave'), true);
      return;
    }
    const values = columnValues(
      table,
      col,
      (r, c) => calc.value(wb.active, r, c),
      (r, c) => calc.shown(wb.active, r, c),
    );
    const title = t('filterColumnTitle', { col: colName(col) });
    const answer = await filterDialog(t, title, values, current?.columns.get(col));
    if (answer !== undefined) {
      const filter: SheetFilter = current ?? { rect: table, columns: new Map(), hidden: new Set() };
      if (answer) filter.columns.set(col, answer);
      else filter.columns.delete(col);
      filters.set(id, filter);
      refilter();
    }
    focusGrid();
  }

  async function columnMenu(col: number): Promise<void> {
    if (document.querySelector('dialog[open]')) return;
    commit();
    const filtered = filters.get(sheet().id)?.columns.has(col);
    await menuDialog(t, t('columnMenu', { col: colName(col) }), [
      { label: t('sortAsc'), run: () => void sortRows(col, false) },
      { label: t('sortDesc'), run: () => void sortRows(col, true) },
      { label: t('filterColumn'), run: () => void filterColumn(col) },
      ...(filtered
        ? [
            {
              label: t('filterClearColumn'),
              run: () => {
                filters.get(sheet().id)?.columns.delete(col);
                refilter();
              },
            },
          ]
        : []),
      { label: t('autoFitColumn'), run: () => autoFit([col]) },
    ]);
    // A dialog opened by the chosen action keeps the focus.
    if (!document.querySelector('dialog[open]')) focusGrid();
  }

  // --- files ---

  function sheetFromInputs(target: Workbook, name: string, inputs: string[][]): Sheet {
    const s = newSheet(uniqueSheetName(target, name));
    inputs.forEach((line, r) => line.forEach((raw, c) => raw && (s.cells[key(r, c)] = raw)));
    ensureSize(s, inputs.length + 20, inputs.reduce((max, line) => Math.max(max, line.length), 0) + 5);
    return s;
  }

  function addSheetFromInputs(name: string, inputs: string[][], total: number): void {
    book(() => {
      wb.sheets.push(sheetFromInputs(wb, name, inputs));
      wb.active = wb.sheets.length - 1;
      anchor = extent = { r: 0, c: 0 };
    });
    body.scrollTop = body.scrollLeft = 0;
    if (total > MAX_SHEET_ROWS) host.announce(t('truncated', { n: MAX_SHEET_ROWS }));
  }

  async function readCsv(file: File): Promise<{ inputs: string[][]; total: number }> {
    const { text } = decodeText(new Uint8Array(await file.arrayBuffer()));
    const [header = [], ...rows] = parseCsv(text);
    return { inputs: rowsToInputs(header.map((v) => v ?? ''), rows.slice(0, MAX_SHEET_ROWS)), total: rows.length };
  }

  const readXlsxFile = async (file: File): Promise<Workbook> => readXlsx(new Uint8Array(await file.arrayBuffer()));

  /** Opens a CSV or XLSX file as sheets of the current book. */
  const importFile = (file: File): Promise<void> =>
    operate(async () => {
      commit();
      if (isXlsx(file)) {
        const imported = await readXlsxFile(file);
        book(() => {
          // Imported sheets keep their references when renamed to avoid clashes.
          imported.sheets.forEach((s, i) => {
            if (findSheet(wb, s.name) < 0) return;
            const all: Workbook = { ...wb, sheets: [...wb.sheets, ...imported.sheets] };
            renameSheet(imported, i, uniqueSheetName(all, s.name));
          });
          const first = wb.sheets.length;
          wb.sheets.push(...imported.sheets);
          wb.active = first + imported.active;
          anchor = extent = { r: 0, c: 0 };
        });
        host.announce(t('done'));
      } else {
        const { inputs, total } = await readCsv(file);
        host.announce(t('done'));
        addSheetFromInputs(baseName(file), inputs, total);
      }
    });

  /** Opens a CSV or XLSX file as a book of its own, named after the file. */
  const importAsBook = (file: File): Promise<void> =>
    switchTo(async () => {
      const name = baseName(file);
      if (isXlsx(file)) {
        const added = await create({ name, wb: await readXlsxFile(file) });
        host.announce(t('done'));
        return added;
      }
      const { inputs, total } = await readCsv(file);
      const imported: Workbook = { version: 1, sheets: [], active: 0 };
      imported.sheets.push(sheetFromInputs(imported, name, inputs));
      const added = await create({ name, wb: imported });
      host.announce(total > MAX_SHEET_ROWS ? t('truncated', { n: MAX_SHEET_ROWS }) : t('done'));
      return added;
    });

  // --- editing ---

  function beginEdit(mode: 'enter' | 'edit', text?: string): void {
    editing = mode;
    if (text !== undefined) sink.value = text;
    sink.classList.add('editing');
    sink.inputMode = 'text';
    fitEditor();
    sink.setSelectionRange(sink.value.length, sink.value.length);
    formulaBar.value = sink.value;
    requestAnimationFrame(keepEditorVisible);
  }

  /** Scrolls the field being typed into above the on-screen keyboard. */
  function keepEditorVisible(): void {
    const view = window.visualViewport;
    if (!view) return;
    // The height the keyboard covers; pinch zoom alone does not count.
    const covered = window.innerHeight - view.height * view.scale;
    const open = !!editing && covered > 120;
    element.style.paddingBottom = open ? `${covered}px` : '';
    if (!open) return;
    const field = document.activeElement === formulaBar ? formulaBar : sink;
    if (field === sink) reveal(anchor);
    const box = field.getBoundingClientRect();
    const bottom = view.offsetTop + view.height - 8;
    if (box.bottom > bottom) window.scrollBy(0, box.bottom - bottom);
    else if (box.top < view.offsetTop) window.scrollBy(0, box.top - view.offsetTop - 8);
  }
  window.visualViewport?.addEventListener('resize', keepEditorVisible);

  function fitEditor(): void {
    const parts = sink.value.split('\n');
    const longest = parts.reduce((max, l) => Math.max(max, l.length), 0);
    sink.style.width = `${Math.max(layout('col').size(anchor.c), Math.min(640, longest * 9 + 24))}px`;
    sink.style.height = `${Math.max(layout('row').size(anchor.r), parts.length * ROW_H)}px`;
  }

  function stopEdit(): void {
    editing = null;
    sink.value = '';
    sink.classList.remove('editing');
    element.style.paddingBottom = '';
  }

  /** Stores the editor's text in the active cell. */
  function commit(): void {
    if (!editing) return;
    const value = sink.value;
    const at = { ...anchor };
    stopEdit();
    enter(at, value);
  }

  function cancel(): void {
    stopEdit();
    paint();
  }

  function focusGrid(): void {
    sink.focus({ preventScroll: true });
  }

  function select(next: Pos, extend = false): void {
    const s = sheet();
    next = clampPos(next);
    // The grid grows as the user moves toward its end.
    if (next.r >= s.rows - 1 || next.c >= s.cols - 1) ensureSize(s, next.r + 51, next.c + 11);
    if (extend) extent = next;
    else anchor = extent = next;
    reveal(extend ? extent : anchor);
    paint();
  }

  /** Ctrl+arrow: jumps to the edge of the current block of data. */
  function jump(from: Pos, dr: number, dc: number): Pos {
    const s = sheet();
    const filled = (p: Pos): boolean => getRaw(s, p.r, p.c) !== '';
    const inside = (p: Pos): boolean => p.r >= 0 && p.c >= 0 && p.r < s.rows && p.c < s.cols;
    const step = (p: Pos): Pos => {
      let r = p.r + dr;
      if (dr) while (hiddenRows().has(r)) r += dr;
      return { r, c: p.c + dc };
    };
    let p = from;
    if (filled(p) && inside(step(p)) && filled(step(p))) {
      while (inside(step(p)) && filled(step(p))) p = step(p);
      return p;
    }
    p = step(p);
    while (inside(p) && !filled(p)) {
      if (!inside(step(p))) return p;
      p = step(p);
    }
    return inside(p) ? p : from;
  }

  function move(dr: number, dc: number, extend: boolean, toEdge = false): void {
    const from = extend ? extent : anchor;
    const next = toEdge
      ? jump(from, dr, dc)
      : { r: stepVisible(from.r, dr, MAX_ROWS, hiddenRows()), c: from.c + dc };
    select(next, extend);
  }

  /** Shows a search result, switching sheets when needed. */
  function goTo(match: Match): void {
    commit();
    if (match.sheet !== wb.active) {
      wb.active = match.sheet;
      relayout();
      body.scrollTop = body.scrollLeft = 0;
      saver.touch();
      drawAll();
    }
    anchor = extent = clampPos({ r: match.row, c: match.col });
    paint();
    reveal(anchor);
  }

  /** Shift+Space and Ctrl+Space. */
  function selectLines(axis: Axis): void {
    const sel = selection();
    if (axis === 'row') {
      anchor = { r: sel.top, c: 0 };
      extent = { r: sel.bottom, c: sheet().cols - 1 };
    } else {
      anchor = { r: 0, c: sel.left };
      extent = { r: sheet().rows - 1, c: sel.right };
    }
    paint();
  }

  /** Ctrl+D and Ctrl+R. */
  function fill(axis: Axis): void {
    const sel = selection();
    if ((sel.bottom - sel.top + 1) * (sel.right - sel.left + 1) > MAX_FORMAT_CELLS) {
      host.announce(t('fillLimited'), true);
      return;
    }
    writeCells((s) => fillRect(s, sel, axis, hiddenRows()));
  }

  /** The last row and column holding data, for Ctrl+End. */
  function lastCell(): Pos {
    const used = usedSize(sheet());
    let r = Math.max(0, used.rows - 1);
    while (hiddenRows().has(r)) r--;
    return { r, c: Math.max(0, used.cols - 1) };
  }

  /** Ctrl+; is today and Ctrl+Shift+; the time. On a Japanese keyboard `:` is the time too. */
  const stampKey = (e: KeyboardEvent): 'date' | 'time' | null => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey) return null;
    if (e.code === 'Semicolon' || e.key === ';') return e.shiftKey ? 'time' : 'date';
    return e.key === ':' ? 'time' : null;
  };

  /** Types the date or time at the caret while editing, or into the active cell. */
  function typeStamp(kind: 'date' | 'time', field: HTMLInputElement | HTMLTextAreaElement): void {
    const text = nowInputs()[kind];
    if (!editing && field === formulaBar) beginEdit('edit', formulaBar.value);
    if (!editing) {
      enter({ ...anchor }, text);
      return;
    }
    const end = field.value.length;
    field.setRangeText(text, field.selectionStart ?? end, field.selectionEnd ?? end, 'end');
    if (field === formulaBar) sink.value = formulaBar.value;
    else formulaBar.value = sink.value;
    fitEditor();
  }

  /** Browser shortcuts that would reload or bookmark in the middle of typing. */
  const isFillKey = (e: KeyboardEvent): boolean =>
    (e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && ['d', 'r'].includes(e.key.toLowerCase());

  sink.addEventListener('keydown', (event) => {
    const e = event;
    if (e.isComposing || e.keyCode === 229) return;
    const mod = e.ctrlKey || e.metaKey;
    const stamp = stampKey(e);
    if (stamp) {
      e.preventDefault();
      typeStamp(stamp, sink);
      return;
    }
    if (editing) {
      if (isFillKey(e)) e.preventDefault();
      const arrows: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
      if (e.key === 'Enter' && !e.altKey) {
        e.preventDefault();
        commit();
        move(e.shiftKey ? -1 : 1, 0, false);
      } else if (e.key === 'Tab') {
        e.preventDefault();
        commit();
        move(0, e.shiftKey ? -1 : 1, false);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        cancel();
      } else if (editing === 'enter' && arrows[e.key] && !e.shiftKey && !mod) {
        e.preventDefault();
        commit();
        move(...arrows[e.key]!, false);
      } else if (e.key === 'Enter' && e.altKey) {
        e.preventDefault();
        sink.setRangeText('\n', sink.selectionStart, sink.selectionEnd, 'end');
        fitEditor();
      }
      return;
    }
    const handled = ((): boolean => {
      if (e.key === 'Escape' && findBar.isOpen()) {
        findBar.close();
        return true;
      }
      if (e.altKey && e.key === 'ArrowDown') {
        const filter = filters.get(sheet().id);
        const heading = filter && anchor.r === filter.rect.top && anchor.c >= filter.rect.left && anchor.c <= filter.rect.right;
        void (heading ? filterColumn(anchor.c) : columnMenu(anchor.c));
        return true;
      }
      switch (e.key) {
        case 'ArrowUp':
          move(-1, 0, e.shiftKey, mod);
          return true;
        case 'ArrowDown':
          move(1, 0, e.shiftKey, mod);
          return true;
        case 'ArrowLeft':
          move(0, -1, e.shiftKey, mod);
          return true;
        case 'ArrowRight':
          move(0, 1, e.shiftKey, mod);
          return true;
        case 'Enter':
          move(e.shiftKey ? -1 : 1, 0, false);
          return true;
        case 'Tab':
          move(0, e.shiftKey ? -1 : 1, false);
          return true;
        case 'Home':
          select(mod ? { r: 0, c: 0 } : { r: anchor.r, c: 0 }, e.shiftKey);
          return true;
        case 'End':
          if (!mod) return false;
          select(lastCell(), e.shiftKey);
          return true;
        case ' ':
          if (e.shiftKey && !mod) selectLines('row');
          else if (e.ctrlKey && !e.shiftKey) selectLines('col');
          else return false;
          return true;
        case 'PageDown':
        case 'PageUp': {
          const rows = layout('row');
          const count = sheet().rows;
          const first = rows.indexAt(body.scrollTop, count);
          const last = rows.indexAt(body.scrollTop + body.clientHeight, count);
          let visible = 0;
          for (let r = first; r < last; r++) if (!hiddenRows().has(r)) visible++;
          const page = Math.max(1, visible - 1);
          move(e.key === 'PageDown' ? page : -page, 0, e.shiftKey);
          return true;
        }
        case 'F2':
          beginEdit('edit', editText(sheet(), anchor.r, anchor.c));
          return true;
        case 'Delete':
        case 'Backspace':
          writeCells((s) => clearRect(s, selection(), false, hiddenRows()));
          return true;
      }
      // AltGr arrives as Ctrl+Alt and is for typing.
      if (!mod || e.altKey) return false;
      if (isFillKey(e)) {
        fill(e.key.toLowerCase() === 'd' ? 'row' : 'col');
        return true;
      }
      switch (e.key.toLowerCase()) {
        case 'z':
          if (e.shiftKey) redo();
          else undo();
          return true;
        case 'y':
          redo();
          return true;
        case 'a':
          anchor = { r: 0, c: 0 };
          extent = { r: sheet().rows - 1, c: sheet().cols - 1 };
          paint();
          return true;
      }
      return false;
    })();
    if (handled) e.preventDefault();
  });

  // Typing (including an IME composition) on a selected cell starts editing it.
  sink.addEventListener('compositionstart', () => {
    if (!editing) beginEdit('enter');
  });
  sink.addEventListener('input', () => {
    if (!editing) beginEdit('enter');
    fitEditor();
    formulaBar.value = sink.value;
  });

  formulaBar.addEventListener('focus', () => {
    if (editing) return;
    formulaBar.value = editText(sheet(), anchor.r, anchor.c);
  });
  formulaBar.addEventListener('input', () => {
    // Text typed here is an edit too, so that switching books or closing the page keeps it.
    if (!editing) beginEdit('edit', formulaBar.value);
    else sink.value = formulaBar.value;
  });
  formulaBar.addEventListener('keydown', (e) => {
    if (e.isComposing || e.keyCode === 229) return;
    const stamp = stampKey(e);
    if (stamp) {
      e.preventDefault();
      typeStamp(stamp, formulaBar);
    } else if (isFillKey(e)) {
      e.preventDefault();
    } else if (e.key === 'Enter' || e.key === 'Tab') {
      e.preventDefault();
      const value = formulaBar.value;
      const at = { ...anchor };
      stopEdit();
      enter(at, value);
      focusGrid();
      if (e.key === 'Enter') move(e.shiftKey ? -1 : 1, 0, false);
      else move(0, e.shiftKey ? -1 : 1, false);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      stopEdit();
      focusGrid();
      paint();
    }
  });

  // --- clipboard ---

  function copy(event: ClipboardEvent, cut: boolean): void {
    if (editing || !event.clipboardData) return;
    event.preventDefault();
    const sel = selection();
    const hidden = hiddenRows();
    // Only the visible rows are copied.
    const clip = copyRect(sheet(), sel, hidden);
    const shown: string[][] = [];
    for (const r of clip.rows) {
      const line: string[] = [];
      // Unrounded values and ISO dates, so that pasting elsewhere does not change them.
      for (let c = sel.left; c <= sel.right; c++) {
        line.push(exportValue(calc.value(wb.active, r, c), getFormat(sheet(), r, c)));
      }
      shown.push(line);
    }
    const text = toTsv(shown);
    event.clipboardData.setData('text/plain', text);
    clipboard = { text, clip };
    if (cut) writeCells((s) => clearRect(s, sel, true, hidden));
  }

  sink.addEventListener('copy', (e) => copy(e, false));
  sink.addEventListener('cut', (e) => copy(e, true));
  sink.addEventListener('paste', (event) => {
    if (editing || !event.clipboardData) return;
    event.preventDefault();
    const text = event.clipboardData.getData('text/plain');
    const internal = clipboard && clipboard.text === text ? clipboard.clip : null;
    const cells = internal ? internal.cells : parseTsv(text);
    const hidden = hiddenRows();
    if (hidden.size) {
      // Writing into rows that cannot be seen would silently replace their data.
      const target = pasteArea(selection(), cells);
      for (let r = target.top; r <= target.bottom; r++) {
        if (!hidden.has(r)) continue;
        host.announce(t('filterPasteBlocked'), true);
        return;
      }
    }
    const area = writeCells((s) =>
      pasteBlock(s, selection(), cells, internal?.origin, internal?.formats, internal?.rows),
    );
    anchor = { r: area.top, c: area.left };
    extent = { r: area.bottom, c: area.right };
    paint();
  });

  // --- resizing ---

  interface Resize {
    axis: Axis;
    targets: number[];
    before: SizeSet;
    start: number;
    size: number;
    pointer: number;
    moved: boolean;
  }
  let resizing: Resize | null = null;
  let lastGrip = { axis: 'col' as Axis, line: -1, time: 0 };

  /** The dragged line, or every selected one when it is among selected whole columns (rows). */
  function resizeTargets(axis: Axis, line: number): number[] {
    const s = sheet();
    const sel = selection();
    const from = axis === 'col' ? sel.left : sel.top;
    const to = axis === 'col' ? sel.right : sel.bottom;
    const whole =
      axis === 'col' ? sel.top === 0 && sel.bottom >= s.rows - 1 : sel.left === 0 && sel.right >= s.cols - 1;
    if (!whole || line < from || line > to) return [line];
    const all = Array.from({ length: to - from + 1 }, (_, i) => from + i);
    return axis === 'col' ? all : all.filter((r) => !hiddenRows().has(r));
  }

  const sizeSet = (axis: Axis, targets: number[]): SizeSet => targets.map((n) => [n, getSize(sheet(), axis, n)]);

  /** Records sizes already applied to the sheet as one undoable step. */
  function finishResize(axis: Axis, before: SizeSet): void {
    const after = sizeSet(
      axis,
      before.map(([n]) => n),
    );
    if (after.every(([, px], i) => px === before[i]![1])) return;
    record({ kind: 'sizes', sheet: sheet().id, axis, before, after, at: { ...anchor } });
    changed();
  }

  /** Widths that fit the widest shown value of each column. */
  function autoFit(targets: number[]): void {
    const s = sheet();
    const before = sizeSet('col', targets);
    const context = document.createElement('canvas').getContext('2d')!;
    const style = getComputedStyle(grid);
    context.font = `${style.fontSize} ${style.fontFamily}`;
    const widest = new Map<number, number>(targets.map((c) => [c, 0]));
    for (const k of Object.keys(s.cells)) {
      const [r, c] = k.split(',').map(Number) as [number, number];
      let width = widest.get(c);
      if (width === undefined) continue;
      for (const part of calc.shown(wb.active, r, c).split('\n'))width = Math.max(width, context.measureText(part).width);
      widest.set(c, width);
    }
    // Adds the padding and the grid line; an empty column goes back to the default.
    for (const [c, w] of widest) setSize(s, 'col', c, w ? clampSize('col', Math.ceil(w) + 16) : null);
    finishResize('col', before);
  }

  function startResize(axis: Axis, line: number, e: PointerEvent, box: HTMLElement): void {
    const targets = resizeTargets(axis, line);
    // Double clicks are timed here: redrawing and pointer capture get in the way of `dblclick`.
    const again = lastGrip.axis === axis && lastGrip.line === line && e.timeStamp - lastGrip.time < 400;
    lastGrip = { axis, line, time: again ? 0 : e.timeStamp };
    if (again && axis === 'col') {
      autoFit(targets);
      return;
    }
    resizing = {
      axis,
      targets,
      before: sizeSet(axis, targets),
      start: axis === 'col' ? e.clientX : e.clientY,
      size: getSize(sheet(), axis, line),
      pointer: e.pointerId,
      moved: false,
    };
    box.setPointerCapture(e.pointerId);
  }

  function moveResize(e: PointerEvent): void {
    if (!resizing || e.pointerId !== resizing.pointer) return;
    const { axis, targets, start, size } = resizing;
    const delta = (axis === 'col' ? e.clientX : e.clientY) - start;
    // A click alone must not give the other selected lines this one's size.
    if (!delta && !resizing.moved) return;
    resizing.moved = true;
    const next = clampSize(axis, size + delta);
    for (const n of targets) setSize(sheet(), axis, n, next);
    delete layouts[axis];
    paint();
  }

  function endResize(e: PointerEvent): void {
    if (!resizing || e.pointerId !== resizing.pointer) return;
    const { axis, before } = resizing;
    resizing = null;
    finishResize(axis, before);
    focusGrid();
  }

  for (const box of [rowHeadBox, colHeadBox]) {
    box.addEventListener('pointermove', moveResize);
    box.addEventListener('pointerup', endResize);
    box.addEventListener('pointercancel', endResize);
  }

  // --- pointer ---

  const cellAt = (e: MouseEvent): Pos => {
    const box = sizer.getBoundingClientRect();
    return {
      r: layout('row').indexAt(e.clientY - box.top, sheet().rows),
      c: layout('col').indexAt(e.clientX - box.left, sheet().cols),
    };
  };

  /** While a formula is being typed, clicking a cell inserts its address. */
  const pointing = (): boolean =>
    !!editing && sink.value.startsWith('=') && /[=(,+\-*/^&<>:]\s*$/.test(sink.value.slice(0, sink.selectionStart));

  let dragging: 'cells' | 'rows' | 'cols' | null = null;
  let touchStart: { x: number; y: number } | null = null;
  let lastTap: (Pos & { time: number }) | null = null;
  const filterButton = (e: Event): HTMLElement | null => (e.target as HTMLElement).closest<HTMLElement>('[data-filter]');

  sizer.addEventListener('pointerdown', (e) => {
    if (e.button !== 0 || filterButton(e)) return;
    // Inside the editor the pointer places the caret.
    if (editing && e.target === sink) return;
    const p = cellAt(e);
    if (pointing()) {
      e.preventDefault();
      sink.setRangeText(address(p), sink.selectionStart, sink.selectionEnd, 'end');
      fitEditor();
      formulaBar.value = sink.value;
      return;
    }
    if (e.pointerType !== 'mouse') {
      touchStart = { x: e.clientX, y: e.clientY };
      return;
    }
    e.preventDefault();
    commit();
    select(p, e.shiftKey);
    dragging = 'cells';
    sizer.setPointerCapture(e.pointerId);
    focusGrid();
  });
  sizer.addEventListener('pointermove', (e) => {
    if (dragging !== 'cells') return;
    const p = cellAt(e);
    if (p.r !== extent.r || p.c !== extent.c) select(p, true);
  });
  sizer.addEventListener('pointerup', (e) => {
    dragging = null;
    if (!touchStart) return;
    const moved = Math.hypot(e.clientX - touchStart.x, e.clientY - touchStart.y) > 10;
    touchStart = null;
    if (moved) return;
    const p = cellAt(e);
    // Double taps are timed here: not every touch browser sends `dblclick`.
    const again = lastTap && lastTap.r === p.r && lastTap.c === p.c && e.timeStamp - lastTap.time < 400;
    lastTap = again ? null : { ...p, time: e.timeStamp };
    commit();
    if (again) {
      select(p);
      beginEdit('edit', editText(sheet(), anchor.r, anchor.c));
      // Focusing anew opens the keyboard.
      sink.blur();
      focusGrid();
      return;
    }
    // The on-screen keyboard only opens when the user asks to edit.
    sink.inputMode = 'none';
    select(p);
    focusGrid();
  });
  sizer.addEventListener('pointercancel', () => {
    dragging = null;
    touchStart = null;
  });
  // The mouse events a browser sends after a tap would take the focus from the editor.
  sizer.addEventListener('mousedown', (e) => {
    if (!(editing && e.target === sink)) e.preventDefault();
  });
  sizer.addEventListener('click', (e) => {
    const button = filterButton(e);
    if (button) void filterColumn(Number(button.dataset.filter));
  });
  sizer.addEventListener('dblclick', (e) => {
    if (editing || filterButton(e)) return;
    const p = cellAt(e);
    select(p);
    beginEdit('edit', editText(sheet(), p.r, p.c));
    sink.blur();
    focusGrid();
  });

  const headerPointer = (axis: 'rows' | 'cols') => (e: PointerEvent) => {
    const target = (e.target as HTMLElement).closest<HTMLElement>(axis === 'rows' ? '[data-row]' : '[data-col]');
    // The column menu button acts on `click`, so the pointer is left alone here.
    if (!target || e.button !== 0 || (e.target as HTMLElement).closest('[data-menu]')) return;
    e.preventDefault();
    commit();
    const grip = (e.target as HTMLElement).closest<HTMLElement>('[data-resize]');
    if (grip) {
      const box = axis === 'rows' ? rowHeadBox : colHeadBox;
      startResize(axis === 'rows' ? 'row' : 'col', Number(grip.dataset.resize), e, box);
      return;
    }
    const n = Number(axis === 'rows' ? target.dataset.row : target.dataset.col);
    const s = sheet();
    if (axis === 'rows') {
      if (!e.shiftKey) anchor = { r: n, c: 0 };
      extent = { r: n, c: s.cols - 1 };
    } else {
      if (!e.shiftKey) anchor = { r: 0, c: n };
      extent = { r: s.rows - 1, c: n };
    }
    dragging = axis;
    paint();
    focusGrid();
  };
  rowHeadBox.addEventListener('pointerdown', headerPointer('rows'));
  colHeadBox.addEventListener('pointerdown', headerPointer('cols'));
  colHeadBox.addEventListener('click', (e) => {
    const button = (e.target as HTMLElement).closest<HTMLElement>('[data-menu]');
    if (button) void columnMenu(Number(button.dataset.menu));
  });
  colHeadBox.addEventListener('contextmenu', (e) => {
    const head = (e.target as HTMLElement).closest<HTMLElement>('[data-col]');
    if (!head) return;
    e.preventDefault();
    void columnMenu(Number(head.dataset.col));
  });
  const headerMove = (e: PointerEvent): void => {
    if (dragging !== 'rows' && dragging !== 'cols') return;
    const el = document.elementFromPoint(e.clientX, e.clientY)?.closest<HTMLElement>('[data-row],[data-col]');
    if (dragging === 'rows' && el?.dataset.row) extent = { r: Number(el.dataset.row), c: sheet().cols - 1 };
    else if (dragging === 'cols' && el?.dataset.col) extent = { r: sheet().rows - 1, c: Number(el.dataset.col) };
    else return;
    paint();
  };
  rowHeadBox.addEventListener('pointermove', headerMove);
  colHeadBox.addEventListener('pointermove', headerMove);
  addEventListener('pointerup', () => {
    if (dragging === 'rows' || dragging === 'cols') dragging = null;
  });
  cornerEl.addEventListener('pointerdown', (e) => {
    e.preventDefault();
    commit();
    anchor = { r: 0, c: 0 };
    extent = { r: sheet().rows - 1, c: sheet().cols - 1 };
    paint();
    focusGrid();
  });
  // Wheel over the headers scrolls the grid.
  for (const box of [rowHeadBox, colHeadBox]) {
    box.addEventListener('wheel', (e) => {
      body.scrollTop += e.deltaY;
      body.scrollLeft += e.deltaX;
    }, { passive: true });
  }

  drawAll();
  if (opened.unsaved) saver.touch();
  if (opened.error) host.announce(`${t('saveFailed')}: ${message(opened.error)}`, true);
  else if (opened.unreadable.length) host.announce(t('bookUnreadable', { names: opened.unreadable.join(', ') }), true);
  else if (opened.legacyUnreadable) host.announce(t('legacyUnreadable'), true);

  return {
    element,
    update(): void {
      body.scrollTop = scroll.top;
      body.scrollLeft = scroll.left;
      drawAll();
    },
    addSheetFromRows(name, columns, rows): void {
      commit();
      addSheetFromInputs(name, rowsToInputs(columns, rows.slice(0, MAX_SHEET_ROWS)), rows.length);
    },
  };
}
