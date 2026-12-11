import { MAX_COLS, MAX_ROWS, rewriteRefs, shiftFormula, type CellRef, type RefSpan } from './formula';

export interface Sheet {
  id: string;
  name: string;
  rows: number;
  cols: number;
  /** Raw input keyed by `row,col` (0-based). Formulas start with `=`; empty cells have no key. */
  cells: Record<string, string>;
}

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

export const findSheet = (wb: Workbook, name: string): number =>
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

type Axis = 'row' | 'col';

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

function moveCells(sheet: Sheet, axis: Axis, map: (n: number) => number | null): void {
  const cells: Record<string, string> = {};
  for (const [k, raw] of Object.entries(sheet.cells)) {
    const [r, c] = parseKey(k);
    const n = map(axis === 'row' ? r : c);
    if (n === null) continue;
    cells[axis === 'row' ? key(n, c) : key(r, n)] = raw;
  }
  sheet.cells = cells;
}

export function insertLines(wb: Workbook, sheet: Sheet, axis: Axis, index: number, count: number): void {
  const shift = (n: number): number => (n >= index ? n + count : n);
  rewriteTargeting(wb, sheet, (span) => {
    const a = withPos(span.a, axis, shift(at(span.a, axis)));
    const b = span.b && withPos(span.b, axis, shift(at(span.b, axis)));
    return { ...span, a, b };
  });
  moveCells(sheet, axis, shift);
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
  moveCells(sheet, axis, (n) => (n < index ? n : n >= end ? n - count : null));
  if (axis === 'row') sheet.rows = Math.max(1, sheet.rows - count);
  else sheet.cols = Math.max(1, sheet.cols - count);
}

// --- clipboard ---

export interface Clip {
  /** Raw inputs, row by row. */
  cells: string[][];
  origin: { row: number; col: number };
}

export function copyRect(sheet: Sheet, rect: Rect): Clip {
  const cells: string[][] = [];
  for (let r = rect.top; r <= rect.bottom; r++) {
    const line: string[] = [];
    for (let c = rect.left; c <= rect.right; c++) line.push(getRaw(sheet, r, c));
    cells.push(line);
  }
  return { cells, origin: { row: rect.top, col: rect.left } };
}

export function clearRect(sheet: Sheet, rect: Rect): void {
  for (const k of Object.keys(sheet.cells)) {
    const [r, c] = parseKey(k);
    if (r >= rect.top && r <= rect.bottom && c >= rect.left && c <= rect.right) delete sheet.cells[k];
  }
}

/**
 * Writes a block at `target`. When the target selection is a multiple of the
 * block's size, the block is repeated to fill it, as in Excel. Formulas from
 * an internal copy (with `origin`) have their relative references shifted.
 * Returns the written area.
 */
export function pasteBlock(sheet: Sheet, target: Rect, cells: string[][], origin?: Clip['origin']): Rect {
  const height = cells.length;
  const width = Math.max(0, ...cells.map((r) => r.length));
  if (!height || !width) return target;
  const tH = target.bottom - target.top + 1;
  const tW = target.right - target.left + 1;
  const rowsOut = tH % height === 0 ? tH : height;
  const colsOut = tW % width === 0 ? tW : width;
  const rect = {
    top: target.top,
    left: target.left,
    bottom: Math.min(MAX_ROWS, target.top + rowsOut) - 1,
    right: Math.min(MAX_COLS, target.left + colsOut) - 1,
  };
  for (let r = rect.top; r <= rect.bottom; r++) {
    for (let c = rect.left; c <= rect.right; c++) {
      let raw = cells[(r - rect.top) % height]?.[(c - rect.left) % width] ?? '';
      if (origin && raw.startsWith('=')) {
        const dr = r - (origin.row + ((r - rect.top) % height));
        const dc = c - (origin.col + ((c - rect.left) % width));
        raw = `=${shiftFormula(raw.slice(1), dr, dc)}`;
      }
      setRaw(sheet, r, c, raw);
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
