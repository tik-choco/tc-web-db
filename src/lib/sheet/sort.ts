/** Sorting the rows of an area, ordered as Excel does it. */
import { Calc, CellError, type Value } from './calc';
import { dataRect, parseKey, reorderRows, tableAt, type Rect, type Sheet, type Workbook } from './model';

const collator = new Intl.Collator('ja', { numeric: true });

const isBlank = (v: Value): boolean => v === null || v === '';
const rank = (v: Value): number => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 3);

/** Numbers < text < booleans < errors, reversed when descending. Blanks are last either way. */
export function compareValues(a: Value, b: Value, descending = false): number {
  if (isBlank(a) || isBlank(b)) return Number(isBlank(a)) - Number(isBlank(b));
  let d = rank(a) - rank(b);
  if (!d && !(a instanceof CellError)) {
    d = typeof a === 'string' ? collator.compare(a, b as string) : Number(a) - Number(b);
  }
  return descending ? -d : d;
}

export interface SortOptions {
  descending: boolean;
  /** The first row of the area is a heading and stays where it is. */
  header: boolean;
}

/** Sorts the rows of `rect` by the computed values in column `col`. Equal rows keep their order. */
export function sortRange(wb: Workbook, sheetIndex: number, rect: Rect, col: number, options: SortOptions): void {
  const body = { ...rect, top: rect.top + (options.header ? 1 : 0) };
  if (body.bottom <= body.top) return;
  const calc = new Calc(wb);
  const keys: { row: number; value: Value }[] = [];
  for (let r = body.top; r <= body.bottom; r++) keys.push({ row: r, value: calc.value(sheetIndex, r, col) });
  keys.sort((a, b) => compareValues(a.value, b.value, options.descending));
  reorderRows(
    wb.sheets[sheetIndex]!,
    body,
    keys.map((k) => k.row),
  );
}

export interface SortScope {
  rect: Rect;
  /** The area with the data columns beside it, when the selection leaves some out. */
  wider: Rect | null;
}

/** What sorting applies to: the selection, or the table around it when one cell is selected. */
export function sortScope(sheet: Sheet, selection: Rect | null): SortScope | null {
  const data = dataRect(sheet);
  if (!data || !selection) return null;
  if (selection.top === selection.bottom && selection.left === selection.right) {
    const table = tableAt(sheet, { row: selection.top, col: selection.left });
    return table && { rect: table, wider: null };
  }
  // Whole columns or rows are cut down to where the data is.
  const wholeCols = selection.top === 0 && selection.bottom >= sheet.rows - 1;
  const wholeRows = selection.left === 0 && selection.right >= sheet.cols - 1;
  const rect = {
    top: wholeCols ? data.top : selection.top,
    left: wholeRows ? data.left : selection.left,
    bottom: Math.min(selection.bottom, data.bottom),
    right: Math.min(selection.right, data.right),
  };
  if (rect.bottom < rect.top || rect.right < rect.left) return null;
  const beside = Object.keys(sheet.cells).some((k) => {
    const [r, c] = parseKey(k);
    return r >= rect.top && r <= rect.bottom && (c < rect.left || c > rect.right);
  });
  const wider = beside
    ? { ...rect, left: Math.min(data.left, rect.left), right: Math.max(data.right, rect.right) }
    : null;
  return { rect, wider };
}
