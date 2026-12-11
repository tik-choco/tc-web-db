/** Moving data between sheets, CSV and database tables. */
import type { CsvValue } from '../csv';
import { Calc, CellError, exportValue, literal } from './calc';
import { ensureSize, getFormat, key, setFormat, usedSize, type Rect, type Sheet, type Workbook } from './model';

/** A double keeps 15 significant digits: longer numbers (large ids, say) would be rounded. */
function losesDigits(text: string): boolean {
  const mantissa = text.trim().replace(/e.*$/i, '').replace(/[+\-.]/g, '');
  return mantissa.replace(/^0+/, '').replace(/0+$/, '').length > 15;
}

/** Raw input that shows `value` as is: text that would read as a formula, number or boolean is quoted. */
export function asInput(value: string | null): string {
  if (value === null || value === '') return '';
  if (value.startsWith('=') || value.startsWith("'")) return `'${value}`;
  const v = literal(value);
  if (typeof v === 'string') return value;
  // Leading zeros (codes, phone numbers), padded text and long digit strings would be lost
  // as numbers. Dates are text here, so they are written back exactly as they came.
  if (typeof v === 'number') {
    if (value !== value.trim() || /^[+-]?0\d/.test(value.trim())) return `'${value}`;
    if (!Number.isFinite(v) || losesDigits(value)) return `'${value}`;
  }
  if (typeof v === 'boolean' && value !== value.toUpperCase()) return `'${value}`;
  return value;
}

/** Header row and data rows as raw sheet input. */
export const rowsToInputs = (columns: string[], rows: CsvValue[][]): string[][] => [
  columns.map((c) => asInput(c)),
  ...rows.map((r) => r.map(asInput)),
];

/**
 * The format that keeps the trailing zeros of a loaded decimal such as `7.0` or
 * `12.30`; `''` for anything else, including text kept as text.
 */
export function inputFormat(raw: string): string {
  const m = /^[+-]?(?:0|[1-9]\d*)\.(\d*0)$/.exec(raw);
  return m ? `0.${'0'.repeat(m[1]!.length)}` : '';
}

/** Puts loaded raw inputs into an empty sheet, with the formats that show them as they came. */
export function fillSheet(sheet: Sheet, inputs: string[][]): void {
  inputs.forEach((line, r) =>
    line.forEach((raw, c) => {
      if (!raw) return;
      sheet.cells[key(r, c)] = raw;
      const format = inputFormat(raw);
      if (format) setFormat(sheet, r, c, format);
    }),
  );
  ensureSize(sheet, inputs.length + 20, inputs.reduce((max, line) => Math.max(max, line.length), 0) + 5);
}

/** Computed values of an area (the used area by default), dates as ISO text. Blanks become `null`, and errors too unless kept. */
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
      line.push(v === null || (v instanceof CellError && !keepErrors) ? null : exportValue(v, getFormat(sheet, r, c)));
    }
    out.push(line);
  }
  return out;
}
