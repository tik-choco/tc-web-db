import type { MessageKey } from '../i18n';
import { parseCsv, toCsv, type CsvValue } from '../lib/csv';
import { Calc, CellError } from '../lib/sheet/calc';
import { computedRows, rowsToInputs } from '../lib/sheet/convert';
import { colName } from '../lib/sheet/formula';
import {
  addSheet,
  checkSheetName,
  clearRect,
  copyRect,
  deleteLines,
  deleteSheet,
  ensureSize,
  findSheet,
  getRaw,
  key,
  newSheet,
  newWorkbook,
  parseTsv,
  pasteBlock,
  renameSheet,
  setRaw,
  toTsv,
  uniqueSheetName,
  usedSize,
  insertLines,
  type Clip,
  type Rect,
  type Sheet,
  type Workbook,
} from '../lib/sheet/model';
import { loadWorkbook, saveWorkbook } from '../lib/sheet/store';
import { readXlsx, writeXlsx } from '../lib/sheet/xlsx';
import { dialog, download, h } from './dom';

const ROW_H = 26;
const COL_W = 100;
const HEAD_W = 52;
const UNDO_LIMIT = 100;
/** Rows read into a sheet from a table or file. */
export const MAX_SHEET_ROWS = 50_000;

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

type Entry =
  | { kind: 'cells'; sheet: string; before: Record<string, string>; after: Record<string, string>; at: Pos }
  | { kind: 'book'; before: string; after: string };

export async function createSheetView(host: SheetHost): Promise<SheetView> {
  const { t } = host;
  let wb: Workbook = newWorkbook();
  let saveState: 'saved' | 'saving' | 'unsaved' | 'failed' = 'saved';
  try {
    wb = (await loadWorkbook()) ?? wb;
  } catch {
    saveState = 'failed';
  }
  let calc = new Calc(wb);
  let anchor: Pos = { r: 0, c: 0 };
  let extent: Pos = { r: 0, c: 0 };
  let editing: 'enter' | 'edit' | null = null;
  let undoStack: Entry[] = [];
  let redoStack: Entry[] = [];
  let clipboard: { text: string; clip: Clip } | null = null;
  let scroll = { top: 0, left: 0 };
  let saveTimer: ReturnType<typeof setTimeout> | undefined;

  const sheet = (): Sheet => wb.sheets[wb.active]!;
  const selection = (): Rect => ({
    top: Math.min(anchor.r, extent.r),
    left: Math.min(anchor.c, extent.c),
    bottom: Math.max(anchor.r, extent.r),
    right: Math.max(anchor.c, extent.c),
  });
  const address = (p: Pos): string => `${colName(p.c)}${p.r + 1}`;

  // --- elements ---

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
  const sizer = h('div', { class: 'sheet-sizer' }, cellLayer, selectionEl, activeEl, sink);
  const body = h('div', { class: 'sheet-body' }, sizer);
  const grid = h(
    'div',
    { class: 'sheet-grid', role: 'grid', style: `--row-h:${ROW_H}px;--col-w:${COL_W}px;--head-w:${HEAD_W}px` },
    cornerEl,
    colHeadBox,
    rowHeadBox,
    body,
  );
  const tabs = h('div', { class: 'sheet-tabs' });
  const element = h(
    'section',
    { class: 'sheet' },
    tools,
    h('div', { class: 'sheet-bar' }, addressBox, formulaBar),
    grid,
    tabs,
  );

  // --- drawing ---

  function paint(): void {
    const s = sheet();
    sizer.style.width = `${s.cols * COL_W}px`;
    sizer.style.height = `${s.rows * ROW_H}px`;
    colHeads.style.width = `${s.cols * COL_W + 40}px`;
    rowHeads.style.height = `${s.rows * ROW_H + 40}px`;
    const { scrollTop, scrollLeft, clientHeight, clientWidth } = body;
    colHeads.style.transform = `translateX(${-scrollLeft}px)`;
    rowHeads.style.transform = `translateY(${-scrollTop}px)`;
    const r0 = Math.max(0, Math.floor(scrollTop / ROW_H) - 4);
    const r1 = Math.min(s.rows - 1, Math.ceil((scrollTop + (clientHeight || 600)) / ROW_H) + 4);
    const c0 = Math.max(0, Math.floor(scrollLeft / COL_W) - 2);
    const c1 = Math.min(s.cols - 1, Math.ceil((scrollLeft + (clientWidth || 1200)) / COL_W) + 2);
    const sel = selection();

    const cells: HTMLElement[] = [];
    for (let r = r0; r <= r1; r++) {
      for (let c = c0; c <= c1; c++) {
        if (getRaw(s, r, c) === '') continue;
        const v = calc.value(wb.active, r, c);
        const kind = typeof v === 'number' ? 'num' : typeof v === 'boolean' ? 'bool' : v instanceof CellError ? 'err' : 'text';
        const text = calc.display(wb.active, r, c);
        cells.push(
          h('div', { class: `sheet-cell ${kind}`, style: `top:${r * ROW_H}px;left:${c * COL_W}px`, title: text.length > 12 ? text : undefined }, text),
        );
      }
    }
    cellLayer.replaceChildren(...cells);

    const heads: HTMLElement[] = [];
    for (let c = c0; c <= c1; c++) {
      const on = c >= sel.left && c <= sel.right;
      heads.push(h('div', { class: on ? 'on' : '', style: `left:${c * COL_W}px`, 'data-col': c }, colName(c)));
    }
    colHeads.replaceChildren(...heads);
    const rowsOut: HTMLElement[] = [];
    for (let r = r0; r <= r1; r++) {
      const on = r >= sel.top && r <= sel.bottom;
      rowsOut.push(h('div', { class: on ? 'on' : '', style: `top:${r * ROW_H}px`, 'data-row': r }, String(r + 1)));
    }
    rowHeads.replaceChildren(...rowsOut);

    place(selectionEl, sel);
    selectionEl.hidden = sel.top === sel.bottom && sel.left === sel.right;
    place(activeEl, { top: anchor.r, left: anchor.c, bottom: anchor.r, right: anchor.c });
    sink.style.top = `${anchor.r * ROW_H}px`;
    sink.style.left = `${anchor.c * COL_W}px`;
    addressBox.textContent =
      sel.top === sel.bottom && sel.left === sel.right
        ? address(anchor)
        : `${address({ r: sel.top, c: sel.left })}:${address({ r: sel.bottom, c: sel.right })}`;
    if (document.activeElement !== formulaBar) formulaBar.value = editing ? sink.value : getRaw(s, anchor.r, anchor.c);
    grid.setAttribute('aria-rowcount', String(s.rows));
    grid.setAttribute('aria-colcount', String(s.cols));
    sink.setAttribute('aria-label', `${address(anchor)} ${calc.display(wb.active, anchor.r, anchor.c)}`);
  }

  function place(el: HTMLElement, rect: Rect): void {
    el.style.top = `${rect.top * ROW_H}px`;
    el.style.left = `${rect.left * COL_W}px`;
    el.style.width = `${(rect.right - rect.left + 1) * COL_W}px`;
    el.style.height = `${(rect.bottom - rect.top + 1) * ROW_H}px`;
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
    const top = p.r * ROW_H;
    const left = p.c * COL_W;
    if (top < body.scrollTop) body.scrollTop = top;
    else if (top + ROW_H > body.scrollTop + body.clientHeight) body.scrollTop = top + ROW_H - body.clientHeight;
    if (left < body.scrollLeft) body.scrollLeft = left;
    else if (left + COL_W > body.scrollLeft + body.clientWidth) body.scrollLeft = left + COL_W - body.clientWidth;
  }

  function drawTools(): void {
    const s = sheet();
    const file = h('input', {
      type: 'file',
      class: 'sr-only',
      accept: '.csv,.xlsx,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'data-key': 'sheet-import',
      onchange: () => {
        const picked = file.files?.[0];
        file.value = '';
        if (picked) void importFile(picked);
      },
    });
    const tables = host.tables();
    const picker = h(
      'select',
      { 'aria-label': t('table'), 'data-key': 'sheet-table' },
      ...tables.map(([value, label]) => h('option', { value }, label)),
    );
    const button = (label: MessageKey, onclick: () => void, extra: Record<string, string | boolean> = {}): HTMLButtonElement =>
      h('button', { type: 'button', 'data-key': `sheet:${label}`, onclick, ...extra }, t(label));
    tools.replaceChildren(
      button('undo', undo, { disabled: !undoStack.length, title: 'Ctrl+Z' }),
      button('redo', redo, { disabled: !redoStack.length, title: 'Ctrl+Y' }),
      button('insertRow', () => lines('row', 'insert')),
      button('deleteRow', () => lines('row', 'delete')),
      button('insertCol', () => lines('col', 'insert')),
      button('deleteCol', () => lines('col', 'delete')),
      h('label', { class: 'button' }, t('openSheetFile'), file),
      button('exportCsv', () => {
        const rows = computedRows(wb, wb.active, undefined, true);
        download(`${s.name}.csv`, toCsv(rows), 'text/csv;charset=utf-8');
      }),
      button('exportXlsx', () =>
        download('tc-db.xlsx', writeXlsx(wb), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
      ),
      ...(tables.length ? [picker, button('fromTable', () => host.loadTable(picker.value))] : []),
      button('toTable', () => void toTable()),
      h('span', { class: `sheet-save ${saveState}` }, t(saveState === 'saved' ? 'saved' : saveState === 'failed' ? 'saveFailed' : 'saving')),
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
    drawTools();
    drawTabs();
    paint();
  }

  // --- changes ---

  function changed(): void {
    calc = new Calc(wb);
    saveState = 'unsaved';
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => void save(), 400);
    drawAll();
  }

  async function save(): Promise<void> {
    clearTimeout(saveTimer);
    saveTimer = undefined;
    saveState = 'saving';
    try {
      await saveWorkbook(wb);
      if (saveTimer === undefined) saveState = 'saved';
    } catch (e) {
      saveState = 'failed';
      host.announce(`${t('saveFailed')}: ${e instanceof Error ? e.message : String(e)}`, true);
    }
    drawTools();
  }

  const flush = (): void => {
    if (saveTimer !== undefined) void save();
  };
  addEventListener('pagehide', flush);
  document.addEventListener('visibilitychange', () => document.visibilityState === 'hidden' && flush());

  function record(entry: Entry): void {
    undoStack.push(entry);
    if (undoStack.length > UNDO_LIMIT) undoStack.shift();
    redoStack = [];
  }

  /** Writes cells of the active sheet as one undoable step. */
  function writeCells<T>(write: (s: Sheet) => T): T {
    const s = sheet();
    const cells = s.cells;
    const before: Record<string, string> = {};
    const touch = (k: string | symbol): void => {
      if (typeof k === 'string' && !(k in before)) before[k] = cells[k] ?? '';
    };
    // Records the old value of every cell the write touches.
    s.cells = new Proxy(cells, {
      set: (target, k, value: string) => {
        touch(k);
        return Reflect.set(target, k, value);
      },
      deleteProperty: (target, k) => {
        touch(k);
        return Reflect.deleteProperty(target, k);
      },
    });
    let result: T;
    try {
      result = write(s);
    } finally {
      s.cells = cells;
    }
    const after: Record<string, string> = {};
    for (const k of Object.keys(before)) {
      if (before[k] === (cells[k] ?? '')) delete before[k];
      else after[k] = cells[k] ?? '';
    }
    if (Object.keys(after).length) {
      record({ kind: 'cells', sheet: s.id, before, after, at: { ...anchor } });
      changed();
    } else {
      paint();
    }
    return result;
  }

  /** Structural changes are undone by restoring the whole workbook. */
  function book(change: () => void): void {
    const before = JSON.stringify(wb);
    change();
    record({ kind: 'book', before, after: JSON.stringify(wb) });
    anchor = clampPos(anchor);
    extent = clampPos(extent);
    changed();
  }

  function apply(entry: Entry, direction: 'before' | 'after'): void {
    if (entry.kind === 'book') {
      wb = JSON.parse(entry[direction]) as Workbook;
    } else {
      const index = wb.sheets.findIndex((s) => s.id === entry.sheet);
      if (index < 0) return;
      wb.active = index;
      for (const [k, raw] of Object.entries(entry[direction])) {
        const [r, c] = k.split(',').map(Number) as [number, number];
        setRaw(wb.sheets[index]!, r, c, raw);
      }
      anchor = extent = { ...entry.at };
    }
    anchor = clampPos(anchor);
    extent = clampPos(extent);
    changed();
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

  const clampPos = (p: Pos): Pos => ({
    r: Math.max(0, Math.min(p.r, sheet().rows - 1)),
    c: Math.max(0, Math.min(p.c, sheet().cols - 1)),
  });

  function lines(axis: 'row' | 'col', action: 'insert' | 'delete'): void {
    const sel = selection();
    const index = axis === 'row' ? sel.top : sel.left;
    const count = axis === 'row' ? sel.bottom - sel.top + 1 : sel.right - sel.left + 1;
    book(() => (action === 'insert' ? insertLines : deleteLines)(wb, sheet(), axis, index, count));
    focusGrid();
  }

  function switchSheet(index: number): void {
    commit();
    wb.active = index;
    anchor = extent = { r: 0, c: 0 };
    body.scrollTop = body.scrollLeft = 0;
    saveState = 'unsaved';
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => void save(), 400);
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
    if (!(await host.confirm('confirmToTable'))) return;
    host.saveAsTable(sheet().name, rows);
  }

  function addSheetFromInputs(name: string, inputs: string[][], total: number): void {
    book(() => {
      const s = newSheet(uniqueSheetName(wb, name));
      inputs.forEach((line, r) => line.forEach((raw, c) => raw && (s.cells[key(r, c)] = raw)));
      ensureSize(s, inputs.length + 20, Math.max(...inputs.map((l) => l.length), 0) + 5);
      wb.sheets.push(s);
      wb.active = wb.sheets.length - 1;
      anchor = extent = { r: 0, c: 0 };
    });
    body.scrollTop = body.scrollLeft = 0;
    if (total > MAX_SHEET_ROWS) host.announce(t('truncated', { n: MAX_SHEET_ROWS }));
  }

  async function importFile(file: File): Promise<void> {
    try {
      const base = file.name.replace(/\.[^.]*$/, '');
      if (/\.xlsx$/i.test(file.name)) {
        const imported = readXlsx(new Uint8Array(await file.arrayBuffer()));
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
      } else {
        const [header = [], ...rows] = parseCsv(await file.text());
        addSheetFromInputs(base, rowsToInputs(header.map((v) => v ?? ''), rows.slice(0, MAX_SHEET_ROWS)), rows.length);
      }
      host.announce(t('done'));
    } catch (e) {
      host.announce(e instanceof Error ? e.message : String(e), true);
    }
  }

  // --- editing ---

  function beginEdit(mode: 'enter' | 'edit', text?: string): void {
    editing = mode;
    if (text !== undefined) sink.value = text;
    sink.classList.add('editing');
    sink.inputMode = 'text';
    fitEditor();
    sink.setSelectionRange(sink.value.length, sink.value.length);
    formulaBar.value = sink.value;
  }

  function fitEditor(): void {
    const longest = Math.max(...sink.value.split('\n').map((l) => l.length));
    sink.style.width = `${Math.max(COL_W, Math.min(640, longest * 9 + 24))}px`;
    sink.style.height = `${Math.max(1, sink.value.split('\n').length) * ROW_H}px`;
  }

  function stopEdit(): void {
    editing = null;
    sink.value = '';
    sink.classList.remove('editing');
    sink.style.width = sink.style.height = '';
  }

  /** Stores the editor's text in the active cell. */
  function commit(): void {
    if (!editing) return;
    const value = sink.value;
    const at = { ...anchor };
    stopEdit();
    writeCells((s) => setRaw(s, at.r, at.c, value));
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
    const step = (p: Pos): Pos => ({ r: p.r + dr, c: p.c + dc });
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
    const next = toEdge ? jump(from, dr, dc) : { r: from.r + dr, c: from.c + dc };
    select(next, extend);
  }

  sink.addEventListener('keydown', (event) => {
    const e = event;
    if (e.isComposing || e.keyCode === 229) return;
    const mod = e.ctrlKey || e.metaKey;
    if (editing) {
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
        case 'PageDown':
        case 'PageUp': {
          const page = Math.max(1, Math.floor(body.clientHeight / ROW_H) - 1);
          move(e.key === 'PageDown' ? page : -page, 0, e.shiftKey);
          return true;
        }
        case 'F2':
          beginEdit('edit', getRaw(sheet(), anchor.r, anchor.c));
          return true;
        case 'Delete':
        case 'Backspace':
          writeCells((s) => clearRect(s, selection()));
          return true;
      }
      if (!mod) return false;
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
    formulaBar.value = getRaw(sheet(), anchor.r, anchor.c);
  });
  formulaBar.addEventListener('input', () => {
    if (editing) sink.value = formulaBar.value;
  });
  formulaBar.addEventListener('keydown', (e) => {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Enter' || e.key === 'Tab') {
      e.preventDefault();
      const value = formulaBar.value;
      const at = { ...anchor };
      stopEdit();
      writeCells((s) => setRaw(s, at.r, at.c, value));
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
    const clip = copyRect(sheet(), sel);
    const shown: string[][] = [];
    for (let r = sel.top; r <= sel.bottom; r++) {
      const line: string[] = [];
      for (let c = sel.left; c <= sel.right; c++) line.push(calc.display(wb.active, r, c));
      shown.push(line);
    }
    const text = toTsv(shown);
    event.clipboardData.setData('text/plain', text);
    clipboard = { text, clip };
    if (cut) writeCells((s) => clearRect(s, sel));
  }

  sink.addEventListener('copy', (e) => copy(e, false));
  sink.addEventListener('cut', (e) => copy(e, true));
  sink.addEventListener('paste', (event) => {
    if (editing || !event.clipboardData) return;
    event.preventDefault();
    const text = event.clipboardData.getData('text/plain');
    const internal = clipboard && clipboard.text === text ? clipboard.clip : null;
    const cells = internal ? internal.cells : parseTsv(text);
    const area = writeCells((s) => pasteBlock(s, selection(), cells, internal?.origin));
    anchor = { r: area.top, c: area.left };
    extent = { r: area.bottom, c: area.right };
    paint();
  });

  // --- pointer ---

  const cellAt = (e: MouseEvent): Pos => {
    const box = sizer.getBoundingClientRect();
    return clampPos({ r: Math.floor((e.clientY - box.top) / ROW_H), c: Math.floor((e.clientX - box.left) / COL_W) });
  };

  /** While a formula is being typed, clicking a cell inserts its address. */
  const pointing = (): boolean =>
    !!editing && sink.value.startsWith('=') && /[=(,+\-*/^&<>:]\s*$/.test(sink.value.slice(0, sink.selectionStart));

  let dragging: 'cells' | 'rows' | 'cols' | null = null;
  let touchStart: { x: number; y: number } | null = null;

  sizer.addEventListener('pointerdown', (e) => {
    if (e.button !== 0) return;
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
    commit();
    // The on-screen keyboard only opens when the user asks to edit.
    if (!editing) sink.inputMode = 'none';
    select(cellAt(e));
    focusGrid();
  });
  sizer.addEventListener('dblclick', (e) => {
    const p = cellAt(e);
    if (editing) return;
    select(p);
    beginEdit('edit', getRaw(sheet(), p.r, p.c));
    sink.blur();
    focusGrid();
  });

  const headerPointer = (axis: 'rows' | 'cols') => (e: PointerEvent) => {
    const target = (e.target as HTMLElement).closest<HTMLElement>(axis === 'rows' ? '[data-row]' : '[data-col]');
    if (!target || e.button !== 0) return;
    e.preventDefault();
    commit();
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
