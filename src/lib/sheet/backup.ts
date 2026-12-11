/** One JSON file holding every book. */
import { MAX_COLS, MAX_ROWS } from './formula';
import type { NewBook } from './library';
import { cleanWorkbook, parseKey,type Sheet, type Sizes, type Workbook } from './model';

export const BACKUP_FORMAT = 'tc-db-backup';
export const BACKUP_VERSION = 1;

interface BackupBook {
  name: string;
  createdAt: number;
  updatedAt: number;
  workbook: Workbook;
}

export interface Backup {
  format: typeof BACKUP_FORMAT;
  version: typeof BACKUP_VERSION;
  exportedAt: string;
  books: BackupBook[];
}

export function writeBackup(books: Required<NewBook>[], now = new Date()): string {
  const backup: Backup = {
    format: BACKUP_FORMAT,
    version: BACKUP_VERSION,
    exportedAt: now.toISOString(),
    books: books.map(({ name, createdAt, updatedAt, wb }) => ({ name, createdAt, updatedAt, workbook: wb })),
  };
  return JSON.stringify(backup);
}

export function backupFileName(now = new Date()): string {
  const two = (n: number): string => String(n).padStart(2, '0');
  return `tc-db-backup-${now.getFullYear()}${two(now.getMonth() + 1)}${two(now.getDate())}.json`;
}

const fail = (what: string): never => {
  throw new Error(`Invalid backup: ${what}`);
};

const isObject = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

const isCount = (value: unknown, max: number): value is number =>
  Number.isInteger(value) && (value as number) >= 1 && (value as number) <= max;

function readSizes(value: unknown): Sizes | undefined {
  if (value === undefined) return undefined;
  if (!isObject(value)) return fail('sizes');
  for (const [k, v] of Object.entries(value)) {
    if (!/^\d+$/.test(k) || typeof v !== 'number') fail('sizes');
  }
  return { ...(value as Sizes) };
}

function readFormats(value: unknown): Record<string, string> | undefined {
  if (value === undefined) return undefined;
  if (!isObject(value)) return fail('formats');
  for (const [k, code] of Object.entries(value)) {
    if (!/^\d+,\d+$/.test(k) || typeof code !== 'string') fail('formats');
    const [r, c] = parseKey(k);
    if (r >= MAX_ROWS || c >= MAX_COLS) fail('formats');
  }
  return { ...(value as Record<string, string>) };
}

function readSheet(value: unknown): Sheet {
  if (!isObject(value)) return fail('sheet');
  const { id, name, rows, cols, cells, formats, colWidths, rowHeights } = value;
  if (typeof id !== 'string' || !id || typeof name !== 'string' || !name) return fail('sheet');
  if (!isCount(rows, MAX_ROWS) || !isCount(cols, MAX_COLS) || !isObject(cells)) return fail('sheet');
  for (const [k, raw] of Object.entries(cells)) {
    if (!/^\d+,\d+$/.test(k) || typeof raw !== 'string') fail('cell');
    const [r, c] = parseKey(k);
    if (r >= MAX_ROWS || c >= MAX_COLS) fail('cell');
  }
  const sheet: Sheet = { id, name, rows, cols, cells: { ...(cells as Record<string, string>) } };
  const codes = readFormats(formats);
  if (codes) sheet.formats = codes;
  const widths = readSizes(colWidths);
  const heights = readSizes(rowHeights);
  if (widths) sheet.colWidths = widths;
  if (heights) sheet.rowHeights = heights;
  return sheet;
}

function readBook(value: unknown): Required<NewBook> {
  if (!isObject(value)) return fail('book');
  const { name, createdAt, updatedAt, workbook } = value;
  if (typeof name !== 'string' || !name.trim()) return fail('book name');
  if (!Number.isFinite(createdAt) || !Number.isFinite(updatedAt)) return fail('book dates');
  if (!isObject(workbook) || workbook.version !== 1 || !Array.isArray(workbook.sheets) || !workbook.sheets.length) {
    return fail('workbook');
  }
  const sheets = workbook.sheets.map(readSheet);
  if (new Set(sheets.map((s) => s.id)).size !== sheets.length) fail('sheet ids');
  const active = workbook.active;
  if (!Number.isInteger(active) || (active as number) < 0 || (active as number) >= sheets.length) fail('active sheet');
  const wb = cleanWorkbook({ version: 1, sheets, active: active as number });
  return { name, createdAt: createdAt as number, updatedAt: updatedAt as number, wb };
}

/** The whole file is checked before anything is returned; throws if any of it is wrong. */
export function parseBackup(text: string): Required<NewBook>[] {
  let data: unknown;
  try {
    data = JSON.parse(text);
  } catch {
    return fail('not JSON');
  }
  if (!isObject(data) || data.format !== BACKUP_FORMAT) return fail('format');
  if (data.version !== BACKUP_VERSION) return fail('version');
  if (!Array.isArray(data.books) || !data.books.length) return fail('books');
  return data.books.map(readBook);
}
