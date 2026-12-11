/** Hiding the rows of a table that do not match. Nothing is moved or changed, and nothing is stored. */
import type { Value } from './calc';
import type { Rect } from './model';
import { compareValues } from './sort';

export type ColumnFilter =
  /** Shown texts that were unchecked; values that appear later stay visible. */
  | { kind: 'values'; excluded: Set<string> }
  | { kind: 'contains'; text: string };

export interface SheetFilter {
  /** The table; its first row is the heading and is never hidden. */
  rect: Rect;
  columns: Map<number, ColumnFilter>;
  hidden: Set<number>;
}

export function matchesFilter(shown: string, filter: ColumnFilter): boolean {
  return filter.kind === 'values'
    ? !filter.excluded.has(shown)
    : shown.toLowerCase().includes(filter.text.toLowerCase());
}

/** Rows below the heading that fail the filter of any column. */
export function filteredRows(
  rect: Rect,
  columns: Map<number, ColumnFilter>,
  shownAt: (row: number, col: number) => string,
): Set<number> {
  const hidden = new Set<number>();
  if (!columns.size) return hidden;
  for (let r = rect.top + 1; r <= rect.bottom; r++) {
    for (const [c, filter] of columns) {
      if (!matchesFilter(shownAt(r, c), filter)) {
        hidden.add(r);
        break;
      }
    }
  }
  return hidden;
}

/** The distinct shown texts of a column below the heading, in sort order. */
export function columnValues(
  rect: Rect,
  col: number,
  valueAt: (row: number, col: number) => Value,
  shownAt: (row: number, col: number) => string,
): string[] {
  const found = new Map<string, Value>();
  for (let r = rect.top + 1; r <= rect.bottom; r++) {
    const text = shownAt(r, col);
    if (!found.has(text)) found.set(text, valueAt(r, col));
  }
  return [...found].sort((a, b) => compareValues(a[1], b[1])).map(([text]) => text);
}

/** Moves up to `|delta|` visible rows, stopping at the last one that can be reached. */
export function stepVisible(from: number, delta: number, count: number, hidden: ReadonlySet<number>): number {
  const step = Math.sign(delta);
  let row = from;
  for (let n = Math.abs(delta); n > 0; n--) {
    let next = row + step;
    while (hidden.has(next)) next += step;
    if (next < 0 || next >= count) break;
    row = next;
  }
  return row;
}
