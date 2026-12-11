/** Search and replace over the cells of a workbook. */
import { Calc, literal } from './calc';
import { asInput } from './convert';
import { editText, enterValue, getRaw, parseKey, type Workbook } from './model';

export interface FindOptions {
  query: string;
  matchCase: boolean;
  wholeCell: boolean;
  /** Search what the formula bar shows rather than what the cell shows. */
  formulas: boolean;
}

export interface Match {
  sheet: number;
  row: number;
  col: number;
}

export interface Replacement extends Match {
  /** Input to type into the cell. */
  text: string;
}

function pattern({ query, matchCase, wholeCell }: FindOptions, global = false): RegExp {
  const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(wholeCell ? `^(?:${escaped})$` : escaped, `u${matchCase ? '' : 'i'}${global ? 'g' : ''}`);
}

/** Without the apostrophe that only marks an input as text. */
const unquoted = (text: string): string => (text.startsWith("'") ? text.slice(1) : text);

export const compareMatches = (a: Match, b: Match): number => a.sheet - b.sheet || a.row - b.row || a.col - b.col;

/** Matching cells in the given sheets, sheet by sheet in reading order. */
export function findMatches(
  wb: Workbook,
  options: FindOptions,
  sheets: number[],
  skip: (sheet: number, row: number) => boolean = () => false,
): Match[] {
  if (!options.query) return [];
  const test = pattern(options);
  const calc = new Calc(wb);
  const found: Match[] = [];
  for (const index of sheets) {
    const sheet = wb.sheets[index]!;
    for (const k of Object.keys(sheet.cells)) {
      const [row, col] = parseKey(k);
      if (skip(index, row)) continue;
      const text = options.formulas ? unquoted(editText(sheet, row, col)) : calc.shown(index, row, col);
      if (test.test(text)) found.push({ sheet: index, row, col });
    }
  }
  return found.sort(compareMatches);
}

/** The match after (or before) a cell, wrapping around; -1 when there is none. */
export function nextMatch(matches: Match[], from: Match, direction: 1 | -1): number {
  if (!matches.length) return -1;
  if (direction === 1) {
    const i = matches.findIndex((m) => compareMatches(m, from) > 0);
    return i < 0 ? 0 : i;
  }
  for (let i = matches.length - 1; i >= 0; i--) if (compareMatches(matches[i]!, from) < 0) return i;
  return matches.length - 1;
}

/**
 * What replacing in the matched cells would type. The stored input is edited, never
 * the formatted text, so no precision is lost. Formulas are only changed when
 * searching formulas; those and matches that exist only in the formatted look are
 * counted as skipped.
 */
export function planReplace(
  wb: Workbook,
  options: FindOptions,
  replacement: string,
  matches: Match[],
): { changes: Replacement[]; skipped: number } {
  const changes: Replacement[] = [];
  let skipped = 0;
  if (!options.query) return { changes, skipped };
  const test = pattern(options);
  const all = pattern(options, true);
  for (const match of matches) {
    const sheet = wb.sheets[match.sheet]!;
    const raw = getRaw(sheet, match.row, match.col);
    const formula = raw.startsWith('=');
    const text = editText(sheet, match.row, match.col);
    const body = formula ? text : unquoted(text);
    if ((formula && !options.formulas) || !test.test(body)) {
      skipped++;
      continue;
    }
    const next = body.replace(all, () => replacement);
    if (next === body) continue;
    let input = next;
    if (!formula && text.startsWith("'")) input = next && `'${next}`;
    // Text stays text where reading it as a number would drop zeros or digits.
    else if (!formula && typeof literal(raw) === 'string') input = asInput(next);
    changes.push({ sheet: match.sheet, row: match.row, col: match.col, text: input });
  }
  return { changes, skipped };
}

export function applyReplace(wb: Workbook, changes: Replacement[]): void {
  for (const c of changes) enterValue(wb.sheets[c.sheet]!, c.row, c.col, c.text);
}
