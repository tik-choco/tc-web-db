/** Cell values and the conversions Excel applies to them, shared by the evaluator and its functions. */
import { parseDateInput } from './date';
import { ERRORS } from './formula';
import { formatNumber, formatNumeric, formatText } from './numfmt';

export class CellError {
  constructor(readonly code: string) {}
}

/** `null` is an empty cell. */
export type Value = number | string | boolean | CellError | null;

export type Arg = Value | { range: Value[][] };

export const err = (code: string): CellError => new CellError(code);
export const isErr = (v: unknown): v is CellError => v instanceof CellError;

/** The error value a text such as `#N/A` names, or `null`. */
export const errorNamed = (text: string): CellError | null => {
  const code = ERRORS.find((e) => e === text.toUpperCase());
  return code ? err(code) : null;
};

export const NUMBER = /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i;

export function display(v: Value): string {
  if (v === null) return '';
  if (typeof v === 'number') return formatNumber(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (isErr(v)) return v.code;
  return v;
}

/** A value as shown under a format code. */
export function formatValue(v: Value, code: string): string {
  if (typeof v === 'number') return formatNumeric(v, code);
  if (typeof v === 'string') return formatText(v, code);
  return display(v);
}

export function toNumber(v: Value): number | CellError {
  if (v === null) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (isErr(v)) return v;
  const trimmed = v.trim();
  if (NUMBER.test(trimmed)) return Number(trimmed);
  // Text that reads as a date counts as one in calculations, as in Excel.
  return parseDateInput(trimmed)?.serial ?? err('#VALUE!');
}

export function toBool(v: Value): boolean | CellError {
  if (v === null) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (isErr(v)) return v;
  if (/^true$/i.test(v)) return true;
  if (/^false$/i.test(v)) return false;
  return err('#VALUE!');
}

export const toText = (v: Value): string | CellError => (isErr(v) ? v : display(v));

/** Excel orders numbers < text < booleans; text compares case-insensitively. */
export function compare(a: Value, b: Value): number {
  const rank = (v: Value): number => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === 'string') return a.toLowerCase().localeCompare((b as string).toLowerCase());
  return Number(a) - Number(b);
}
