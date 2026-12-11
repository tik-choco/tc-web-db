import { parseDateInput } from './date';
import { MAX_COLS, MAX_ROWS, parseFormula, rewriteRefs, shiftFormula, type CellRef, type RefSpan } from './formula';
import { TEXT_FORMAT, isDateFormat, isPercentFormat, isoFromSerial } from './numfmt';
import { parseNumberInput, parsePercentEntry, percentText } from './numinput';

export interface Sheet {
  id: string;
  name: string;
  rows: number;
  cols: number;
  /** Raw input keyed by `row,col` (0-based). Formulas start with `=`; empty cells have no key. */
  cells: Record<string, string>;
  /** Excel number format codes keyed like `cells`; cells without an entry are General. */
  formats?: Record<string, string>;
  /** Column widths and row heights in px, only where they differ from the default. */
  colWidths?: Sizes;
  rowHeights?: Sizes;
}

/** Sparse sizes keyed by 0-based line number. */
export type Sizes = Record<number, number>;

export interface Workbook {
  version: 1;
  sheets: Sheet[];
  active: number;
}

/** Inclusive rectangle of cells. */
export interface Rect {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

export const DEFAULT_ROWS = 100;
export const DEFAULT_COLS = 26;

export type Axis = 'row' | 'col';

export const SIZE_LIMITS = {
  col: { def: 100, min: 24, max: 1000 },
  row: { def: 26, min: 18, max: 600 },
} as const;

const sizeField = (axis: Axis): 'colWidths' | 'rowHeights' => (axis === 'col' ? 'colWidths' : 'rowHeights');

export const clampSize = (axis: Axis, px: number): number =>
  Math.round(Math.min(SIZE_LIMITS[axis].max, Math.max(SIZE_LIMITS[axis].min, px)));

export const sizesOf = (sheet: Sheet, axis: Axis): Sizes => sheet[sizeField(axis)] ?? {};

export const getSize = (sheet: Sheet, axis: Axis, index: number): number =>
  sheet[sizeField(axis)]?.[index] ?? SIZE_LIMITS[axis].def;

/** `null` (or the default size) removes the entry. */
export function setSize(sheet: Sheet, axis: Axis, index: number, px: number | null): void {
  const field = sizeField(axis);
  const value = px === null ? SIZE_LIMITS[axis].def : clampSize(axis, px);
  if (value !== SIZE_LIMITS[axis].def) (sheet[field] ??= {})[index] = value;
  else if (sheet[field]) {
    delete sheet[field][index];
    if (!Object.keys(sheet[field]).length) delete sheet[field];
  }
}

/** Replaces the sizes of an axis, dropping anything unusable. */
function replaceSizes(sheet: Sheet, axis: Axis, entries: [number, unknown][]): void {
  delete sheet[sizeField(axis)];
  for (const [index, px] of entries) {
    if (Number.isInteger(index) && index >= 0 && typeof px === 'number' && Number.isFinite(px)) {
      setSize(sheet, axis, index, px);
    }
  }
}

/** Repairs sizes and formats read from storage, so that a bad one never makes a book unreadable. */
export function cleanWorkbook(wb: Workbook): Workbook {
  for (const sheet of wb.sheets) {
    const formats: unknown = sheet.formats;
    delete sheet.formats;
    if (typeof formats === 'object' && formats !== null) {
      for (const [k, code] of Object.entries(formats)) {
        if (/^\d+,\d+$/.test(k) && typeof code === 'string') setFormat(sheet, ...parseKey(k), code);
      }
    }
    for (const axis of ['col', 'row'] as const) {
      const entries = Object.entries(sheet[sizeField(axis)] ?? {});
      replaceSizes(
        sheet,
        axis,
        entries.map(([k, v]) => [Number(k), v]),
      );
    }
  }
  return wb;
}

export const key = (row: number, col: number): string => `${row},${col}`;

export const parseKey = (k: string): [number, number] => {
  const comma = k.indexOf(',');
  return [Number(k.slice(0, comma)), Number(k.slice(comma + 1))];
};

const newId = (): string => Math.random().toString(36).slice(2, 10);

export function newSheet(name: string, rows = DEFAULT_ROWS, cols = DEFAULT_COLS): Sheet {
  return { id: newId(), name, rows, cols, cells: {} };
}

export function newWorkbook(): Workbook {
  return { version: 1, sheets: [newSheet('Sheet1')], active: 0 };
}

/** Accepts only data shaped like a workbook, e.g. when reading storage. */
export function isWorkbook(value: unknown): value is Workbook {
  const wb = value as Workbook;
  return (
    !!wb &&
    wb.version === 1 &&
    Array.isArray(wb.sheets) &&
    wb.sheets.length > 0 &&
    Number.isInteger(wb.active) &&
    wb.sheets.every(
      (s) =>
        typeof s?.id === 'string' &&
        typeof s.name === 'string' &&
        Number.isInteger(s.rows) &&
        Number.isInteger(s.cols) &&
        typeof s.cells === 'object' &&
        s.cells !== null,
    )
  );
}

export const getRaw = (sheet: Sheet, row: number, col: number): string => sheet.cells[key(row, col)] ?? '';

export function setRaw(sheet: Sheet, row: number, col: number, raw: string): void {
  if (raw === '') delete sheet.cells[key(row, col)];
  else sheet.cells[key(row, col)] = raw;
  ensureSize(sheet, row + 1, col + 1);
}

export const getFormat = (sheet: Sheet, row: number, col: number): string => sheet.formats?.[key(row, col)] ?? '';

/** `''`, `null` and `General` remove the format. */
export function setFormat(sheet: Sheet, row: number, col: number, code: string | null): void {
  if (code && !/^general$/i.test(code)) (sheet.formats ??= {})[key(row, col)] = code;
  else if (sheet.formats) delete sheet.formats[key(row, col)];
}

/** Date functions typed into an unformatted cell show their result as a date, as in Excel. */
function formulaFormat(src: string): string {
  try {
    const node = parseFormula(src);
    if (node.k !== 'call') return '';
    return node.name === 'TODAY' || node.name === 'DATE' ? 'yyyy-mm-dd' : node.name === 'NOW' ? 'yyyy-mm-dd hh:mm' : '';
  } catch {
    return '';
  }
}

/** Text that would not be read as a formula, number or boolean. */
const isPlainText = (text: string): boolean =>
  !text.startsWith('=') && !/^\s*([+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?|true|false)\s*$/i.test(text);

/**
 * Stores what a user typed (or pasted from elsewhere). Text-formatted cells keep
 * it as text; dates and times become serial numbers with a matching format, and
 * so do `50%`, `1,200` and `¥1,200`. In a percent cell a typed `60` means 60%,
 * unless `pasted` is set.
 */
export function enterValue(sheet: Sheet, row: number, col: number, text: string, pasted = false): void {
  const format = getFormat(sheet, row, col);
  if (format === TEXT_FORMAT) {
    // A leading apostrophe already means text.
    setRaw(sheet, row, col, text.startsWith("'") || isPlainText(text) ? text : `'${text}`);
    return;
  }
  const percent = !pasted && isPercentFormat(format) ? parsePercentEntry(text) : null;
  if (percent !== null) {
    setRaw(sheet, row, col, percent);
    return;
  }
  const date = parseDateInput(text.trim());
  const number = date ? null : parseNumberInput(text);
  setRaw(sheet, row, col, date ? String(date.serial) : (number?.value ?? text));
  if (format) return;
  if (date) setFormat(sheet, row, col, date.format);
  else if (number) setFormat(sheet, row, col, number.format);
  else if (text.startsWith('=')) setFormat(sheet, row, col, formulaFormat(text.slice(1)));
}

/** The text offered for editing a cell: dates as dates, percentages with `%`, and no apostrophe in text cells. */
export function editText(sheet: Sheet, row: number, col: number): string {
  const raw = getRaw(sheet, row, col);
  const format = getFormat(sheet, row, col);
  if (format === TEXT_FORMAT) return raw.startsWith("'") ? raw.slice(1) : raw;
  if (isPercentFormat(format)) return percentText(raw) ?? raw;
  if (!isDateFormat(format) || !/^(\d+\.?\d*|\.\d+)(e-?\d+)?$/i.test(raw)) return raw;
  const text = isoFromSerial(Number(raw), format);
  const back = text === null ? null : parseDateInput(text);
  return back && Math.abs(back.serial - Number(raw)) < 1e-8 ? text! : raw;
}

export function ensureSize(sheet: Sheet, rows: number, cols: number): void {
  sheet.rows = Math.min(MAX_ROWS, Math.max(sheet.rows, rows));
  sheet.cols = Math.min(MAX_COLS, Math.max(sheet.cols, cols));
}

/** Size of the area holding data: 0 × 0 for an empty sheet. */
export function usedSize(sheet: Sheet): { rows: number; cols: number } {
  let rows = 0;
  let cols = 0;
  for (const k of Object.keys(sheet.cells)) {
    const [r, c] = parseKey(k);
    rows = Math.max(rows, r + 1);
    cols = Math.max(cols, c + 1);
  }
  return { rows, cols };
}

/** The smallest area holding every cell with contents; `null` for an empty sheet. */
export function dataRect(sheet: Sheet): Rect | null {
  let rect: Rect | null = null;
  for (const k of Object.keys(sheet.cells)) {
    const [r, c] = parseKey(k);
    if (!rect) rect = { top: r, left: c, bottom: r, right: c };
    else {
      rect.top = Math.min(rect.top, r);
      rect.left = Math.min(rect.left, c);
      rect.bottom = Math.max(rect.bottom, r);
      rect.right = Math.max(rect.right, c);
    }
  }
  return rect;
}

const filledCells = (sheet: Sheet): [number, number][] => Object.keys(sheet.cells).map(parseKey);

/**
 * Excel's CurrentRegion: the block around a cell that is bounded by empty rows
 * and columns, diagonal neighbors included. `null` for an empty cell with
 * nothing around it.
 */
export function currentRegion(sheet: Sheet, pos: { row: number; col: number }): Rect | null {
  const rect = { top: pos.row, left: pos.col, bottom: pos.row, right: pos.col };
  let rest = filledCells(sheet);
  let found = false;
  for (let grown = true; grown; ) {
    grown = false;
    rest = rest.filter(([r, c]) => {
      if (r < rect.top - 1 || r > rect.bottom + 1 || c < rect.left - 1 || c > rect.right + 1) return true;
      rect.top = Math.min(rect.top, r);
      rect.left = Math.min(rect.left, c);
      rect.bottom = Math.max(rect.bottom, r);
      rect.right = Math.max(rect.right, c);
      found = grown = true;
      return false;
    });
  }
  return found ? rect : null;
}

/**
 * The table at a cell, for sorting and filtering: its current region without the
 * empty edge lines an empty start cell adds, so that the heading comes first.
 */
export function tableAt(sheet: Sheet, pos: { row: number; col: number }): Rect | null {
  const region = currentRegion(sheet, pos);
  if (!region) return null;
  const inside = filledCells(sheet).filter(
    ([r, c]) => r >= region.top && r <= region.bottom && c >= region.left && c <= region.right,
  );
  return inside.reduce<Rect>(
    (a, [r, c]) => ({
      top: Math.min(a.top, r),
      left: Math.min(a.left, c),
      bottom: Math.max(a.bottom, r),
      right: Math.max(a.right, c),
    }),
    { top: Infinity, left: Infinity, bottom: -Infinity, right: -Infinity },
  );
}

/** The table a column menu acts on: the one at the active row, otherwise the first in the column. */
export function columnTable(sheet: Sheet, activeRow: number, col: number): Rect | null {
  const here = tableAt(sheet, { row: activeRow, col });
  if (here && col >= here.left && col <= here.right) return here;
  const rows = filledCells(sheet).flatMap(([r, c]) => (c === col ? [r] : []));
  return rows.length ? tableAt(sheet, { row: Math.min(...rows), col }) : null;
}

/**
 * A table with the rows added directly below it and the columns added directly
 * beside it on the right. It stops at the first empty line.
 */
export function growTable(sheet: Sheet, rect: Rect): Rect {
  const cells = filledCells(sheet);
  const out = { ...rect };
  for (let grown = true; grown; ) {
    grown = false;
    if (cells.some(([r, c]) => r === out.bottom + 1 && c >= out.left && c <= out.right)) {
      out.bottom++;
      grown = true;
    }
    if (cells.some(([r, c]) => c === out.right + 1 && r >= out.top && r <= out.bottom)) {
      out.right++;
      grown = true;
    }
  }
  return out;
}

export const findSheet =(wb: Workbook, name: string): number =>
  wb.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());

export function uniqueSheetName(wb: Workbook, base: string): string {
  const clean = base.replace(/[[\]:*?/\\]/g, ' ').trim().slice(0, 31) || 'Sheet';
  let name = clean;
  for (let n = 2; findSheet(wb, name) >= 0; n++) name = `${clean.slice(0, 31 - String(n).length - 1)} ${n}`;
  return name;
}

export type NameProblem = 'empty' | 'invalid' | 'duplicate';

export function checkSheetName(wb: Workbook, name: string, self: number): NameProblem | null {
  if (!name.trim()) return 'empty';
  if (name.length > 31 || /[[\]:*?/\\]/.test(name) || name.startsWith("'") || name.endsWith("'")) return 'invalid';
  const found = findSheet(wb, name);
  return found >= 0 && found !== self ? 'duplicate' : null;
}

export function addSheet(wb: Workbook, name = uniqueSheetName(wb, `Sheet${wb.sheets.length + 1}`)): Sheet {
  const sheet = newSheet(name);
  wb.sheets.push(sheet);
  wb.active = wb.sheets.length - 1;
  return sheet;
}

/** Visits every formula in the workbook with the sheet that holds it. */
function eachFormula(wb: Workbook, fn: (src: string, owner: Sheet) => string): void {
  for (const sheet of wb.sheets) {
    for (const [k, raw] of Object.entries(sheet.cells)) {
      if (!raw.startsWith('=')) continue;
      const next = `=${fn(raw.slice(1), sheet)}`;
      if (next !== raw) sheet.cells[k] = next;
    }
  }
}

export function renameSheet(wb: Workbook, index: number, name: string): void {
  const sheet = wb.sheets[index]!;
  const old = sheet.name.toLowerCase();
  eachFormula(wb, (src) =>
    rewriteRefs(src, (span) => (span.sheet?.toLowerCase() === old ? { ...span, sheet: name } : span)),
  );
  sheet.name = name;
}

/** References to a deleted sheet evaluate to #REF!. */
export function deleteSheet(wb: Workbook, index: number): void {
  if (wb.sheets.length <= 1) return;
  wb.sheets.splice(index, 1);
  wb.active = Math.min(wb.active > index ? wb.active - 1 : wb.active, wb.sheets.length - 1);
}

/** Applies `move` to each reference that points at `target`. */
function rewriteTargeting(wb: Workbook, target: Sheet, move: (span: RefSpan) => RefSpan | null): void {
  const name = target.name.toLowerCase();
  eachFormula(wb, (src, owner) =>
    rewriteRefs(src, (span) => {
      const points = span.sheet === null ? owner === target : span.sheet.toLowerCase() === name;
      return points ? move(span) : span;
    }),
  );
}

const at = (r: CellRef, axis: Axis): number => (axis === 'row' ? r.row : r.col);
const withPos = (r: CellRef, axis: Axis, n: number): CellRef => (axis === 'row' ? { ...r, row: n } : { ...r, col: n });

function moveKeys(entries: Record<string, string>, axis: Axis, map: (n: number) => number | null): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [k, value] of Object.entries(entries)) {
    const [r, c] = parseKey(k);
    const n = map(axis === 'row' ? r : c);
    if (n === null) continue;
    out[axis === 'row' ? key(n, c) : key(r, n)] = value;
  }
  return out;
}

/** Keeps contents and formats with their lines. */
function moveCells(sheet: Sheet, axis: Axis, map: (n: number) => number | null): void {
  sheet.cells = moveKeys(sheet.cells, axis, map);
  if (sheet.formats) sheet.formats = moveKeys(sheet.formats, axis, map);
}

/** Keeps column widths and row heights with their lines. */
function moveSizes(sheet: Sheet, axis: Axis, map: (n: number) => number | null): void {
  const moved: [number, number][] = [];
  for (const [k, px] of Object.entries(sizesOf(sheet, axis))) {
    const n = map(Number(k));
    if (n !== null) moved.push([n, px]);
  }
  replaceSizes(sheet, axis, moved);
}

export function insertLines(wb: Workbook, sheet: Sheet, axis: Axis, index: number, count: number): void {
  const shift = (n: number): number => (n >= index ? n + count : n);
  rewriteTargeting(wb, sheet, (span) => {
    const a = withPos(span.a, axis, shift(at(span.a, axis)));
    const b = span.b && withPos(span.b, axis, shift(at(span.b, axis)));
    return { ...span, a, b };
  });
  moveCells(sheet, axis, shift);
  moveSizes(sheet, axis, shift);
  if (axis === 'row') sheet.rows = Math.min(MAX_ROWS, sheet.rows + count);
  else sheet.cols = Math.min(MAX_COLS, sheet.cols + count);
}

export function deleteLines(wb: Workbook, sheet: Sheet, axis: Axis, index: number, count: number): void {
  const end = index + count;
  rewriteTargeting(wb, sheet, (span) => {
    if (!span.b) {
      const n = at(span.a, axis);
      if (n >= index && n < end) return null;
      return { ...span, a: withPos(span.a, axis, n >= end ? n - count : n) };
    }
    // Ranges shrink; one that lies entirely in the deleted lines is gone.
    const lo = Math.min(at(span.a, axis), at(span.b, axis));
    const hi = Math.max(at(span.a, axis), at(span.b, axis));
    if (lo >= index && hi < end) return null;
    const [first, last] = at(span.a, axis) <= at(span.b, axis) ? [span.a, span.b] : [span.b, span.a];
    const newLo = lo < index ? lo : lo >= end ? lo - count : index;
    const newHi = hi < index ? hi : hi >= end ? hi - count : index - 1;
    return { ...span, a: withPos(first, axis, newLo), b: withPos(last, axis, newHi) };
  });
  const remap = (n: number): number | null => (n < index ? n : n >= end ? n - count : null);
  moveCells(sheet, axis, remap);
  moveSizes(sheet, axis, remap);
  if (axis === 'row') sheet.rows = Math.max(1, sheet.rows - count);
  else sheet.cols = Math.max(1, sheet.cols - count);
}

// --- clipboard ---

export interface Clip {
  /** Raw inputs, row by row. */
  cells: string[][];
  /** Format codes in the same shape; `''` is General. */
  formats: string[][];
  origin: { row: number; col: number };
  /** Source row of each line; they are not adjacent when rows were hidden. */
  rows: number[];
}

const NO_ROWS: ReadonlySet<number> = new Set();

export function copyRect(sheet: Sheet, rect: Rect, skip = NO_ROWS): Clip {
  const cells: string[][] = [];
  const formats: string[][] = [];
  const rows: number[] = [];
  for (let r = rect.top; r <= rect.bottom; r++) {
    if (skip.has(r)) continue;
    rows.push(r);
    const line: string[] = [];
    const codes: string[] = [];
    for (let c = rect.left; c <= rect.right; c++) {
      line.push(getRaw(sheet, r, c));
      codes.push(getFormat(sheet, r, c));
    }
    cells.push(line);
    formats.push(codes);
  }
  return { cells, formats, origin: { row: rows[0] ?? rect.top, col: rect.left }, rows };
}

/**
 * Reorders the rows of an area, as a sort does: the row now at `order[i]` moves to
 * `rect.top + i`, with its formats. Relative references move with their row.
 */
export function reorderRows(sheet: Sheet, rect: Rect, order: number[]): void {
  const block = copyRect(sheet, rect);
  order.forEach((from, i) => {
    const to = rect.top + i;
    for (let c = rect.left; c <= rect.right; c++) {
      let raw = block.cells[from - rect.top]![c - rect.left]!;
      if (raw.startsWith('=')) raw = `=${shiftFormula(raw.slice(1), to - from, 0)}`;
      setRaw(sheet, to, c, raw);
      setFormat(sheet, to, c, block.formats[from - rect.top]![c - rect.left]!);
    }
  });
}

/** Clears contents; formats stay unless `formats` is set (as when cutting). Rows in `skip` are left alone. */
export function clearRect(sheet: Sheet, rect: Rect, formats = false, skip = NO_ROWS): void {
  const inside = (k: string): boolean => {
    const [r, c] = parseKey(k);
    return r >= rect.top && r <= rect.bottom && c >= rect.left && c <= rect.right && !skip.has(r);
  };
  for (const entries of [sheet.cells, ...(formats && sheet.formats ? [sheet.formats] : [])]) {
    for (const k of Object.keys(entries)) if (inside(k)) delete entries[k];
  }
}

/**
 * Ctrl+D (`row`) and Ctrl+R (`col`): the first line of the area is copied over
 * the others, with formats and shifted references. An area one line deep takes
 * the line before it. Rows in `skip` are neither read nor written.
 */
export function fillRect(sheet: Sheet, rect: Rect, axis: Axis, skip = NO_ROWS): void {
  const copy = (fromRow: number, fromCol: number, row: number, col: number): void => {
    let raw = getRaw(sheet, fromRow, fromCol);
    const format = getFormat(sheet, fromRow, fromCol);
    if (raw.startsWith('=')) raw = `=${shiftFormula(raw.slice(1), row - fromRow, col - fromCol)}`;
    setRaw(sheet, row, col, raw);
    setFormat(sheet, row, col, format);
  };
  const rows: number[] = [];
  for (let r = rect.top; r <= rect.bottom; r++) if (!skip.has(r)) rows.push(r);
  if (!rows.length) return;
  if (axis === 'row') {
    let from = rows[0]!;
    let targets = rows.slice(1);
    if (!targets.length) {
      targets = [from];
      do from--;
      while (from >= 0 && skip.has(from));
      if (from < 0) return;
    }
    for (let c = rect.left; c <= rect.right; c++) for (const r of targets) copy(from, c, r, c);
  } else {
    const from = rect.left === rect.right ? rect.left - 1 : rect.left;
    if (from < 0) return;
    for (const r of rows) for (let c = from + 1; c <= rect.right; c++) copy(r, from, r, c);
  }
}

/** The area a paste of `cells` onto the selection `target` writes. */
export function pasteArea(target: Rect, cells: string[][]): Rect {
  const height = cells.length;
  const width = Math.max(0, ...cells.map((r) => r.length));
  if (!height || !width) return target;
  const tH = target.bottom - target.top + 1;
  const tW = target.right - target.left + 1;
  const rowsOut = tH % height === 0 ? tH : height;
  const colsOut = tW % width === 0 ? tW : width;
  return {
    top: target.top,
    left: target.left,
    bottom: Math.min(MAX_ROWS, target.top + rowsOut) - 1,
    right: Math.min(MAX_COLS, target.left + colsOut) - 1,
  };
}

/**
 * Writes a block at `target`. When the target selection is a multiple of the
 * block's size, the block is repeated to fill it, as in Excel. An internal copy
 * (with `origin`) keeps its values and `formats`, with relative references
 * shifted; text from elsewhere is read like typed input. Returns the written area.
 */
export function pasteBlock(
  sheet: Sheet,
  target: Rect,
  cells: string[][],
  origin?: Clip['origin'],
  formats?: string[][],
  sourceRows?: number[],
): Rect {
  const height = cells.length;
  const width = Math.max(0, ...cells.map((r) => r.length));
  if (!height || !width) return target;
  const rect = pasteArea(target, cells);
  for (let r = rect.top; r <= rect.bottom; r++) {
    for (let c = rect.left; c <= rect.right; c++) {
      let raw = cells[(r - rect.top) % height]?.[(c - rect.left) % width] ?? '';
      if (origin && raw.startsWith('=')) {
        const line = (r - rect.top) % height;
        const dr = r - (sourceRows?.[line] ?? origin.row + line);
        const dc = c - (origin.col + ((c - rect.left) % width));
        raw = `=${shiftFormula(raw.slice(1), dr, dc)}`;
      }
      if (!origin) {
        enterValue(sheet, r, c, raw, true);
        continue;
      }
      setRaw(sheet, r, c, raw);
      if (formats) setFormat(sheet, r, c, formats[(r - rect.top) % height]?.[(c - rect.left) % width] ?? '');
    }
  }
  return rect;
}

/** Parses tab-separated text as placed on the clipboard by spreadsheets. */
export function parseTsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let i = 0;
  const src = text.replace(/\r\n?/g, '\n').replace(/\n$/, '');
  if (!src) return [['']];
  for (;;) {
    let value = '';
    if (src[i] === '"') {
      // A quoted field only counts as such when the quote closes the field.
      let j = i + 1;
      let s = '';
      let closed = false;
      for (;;) {
        const q = src.indexOf('"', j);
        if (q < 0) break;
        s += src.slice(j, q);
        if (src[q + 1] === '"') {
          s += '"';
          j = q + 2;
          continue;
        }
        if (q + 1 === src.length || src[q + 1] === '\t' || src[q + 1] === '\n') {
          closed = true;
          j = q + 1;
        }
        break;
      }
      if (closed) {
        value = s;
        i = j;
      }
    }
    if (i < src.length && src[i] !== '\t' && src[i] !== '\n') {
      const end = src.slice(i).search(/[\t\n]/);
      const stop = end < 0 ? src.length : i + end;
      value = src.slice(i, stop);
      i = stop;
    }
    row.push(value);
    if (i >= src.length) break;
    if (src[i] === '\n') {
      rows.push(row);
      row = [];
    }
    i++;
  }
  rows.push(row);
  return rows;
}

export const toTsv = (rows: string[][]): string =>
  rows
    .map((r) => r.map((v) => (/[\t\n\r"]/.test(v) ? `"${v.replaceAll('"', '""')}"` : v)).join('\t'))
    .join('\n');
