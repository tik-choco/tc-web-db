/** Moving data between sheets, CSV and database tables. */
import type { CsvValue } from '../csv';
import { Calc, CellError, display, literal } from './calc';
import { usedSize, type Rect, type Workbook } from './model';

/** Raw input that shows `value` as is: text that would read as a formula, number or boolean is quoted. */
export function asInput(value: string | null): string {
  if (value === null || value === '') return '';
  if (value.startsWith('=') || value.startsWith("'")) return `'${value}`;
  const v = literal(value);
  if (typeof v === 'string') return value;
  // Leading zeros (codes, phone numbers) and padded text would be lost as numbers.
  if (typeof v === 'number' && (value !== value.trim() || /^[+-]?0\d/.test(value.trim()))) return `'${value}`;
  if (typeof v === 'boolean' && value !== value.toUpperCase()) return `'${value}`;
  return value;
}

/** Header row and data rows as raw sheet input. */
export const rowsToInputs = (columns: string[], rows: CsvValue[][]): string[][] => [
  columns.map((c) => asInput(c)),
  ...rows.map((r) => r.map(asInput)),
];

/** Computed values of an area (the used area by default). Blanks become `null`, and errors too unless kept. */
export function computedRows(wb: Workbook, sheetIndex: number, rect?: Rect, keepErrors = false): CsvValue[][] {
  const sheet = wb.sheets[sheetIndex]!;
  const calc = new Calc(wb);
  const used = usedSize(sheet);
  const area = rect ?? { top: 0, left: 0, bottom: used.rows - 1, right: used.cols - 1 };
  const out: CsvValue[][] = [];
  for (let r = area.top; r <= area.bottom; r++) {
    const line: CsvValue[] = [];
    for (let c = area.left; c <= area.right; c++) {
      const v = calc.value(sheetIndex, r, c);
      line.push(v === null || (v instanceof CellError && !keepErrors) ? null : display(v));
    }
    out.push(line);
  }
  return out;
}
