// All names and values here are fictional.
import { describe, expect, it } from 'vitest';
import { decodeText } from '../src/lib/encoding';
import { Calc, type Value } from '../src/lib/sheet/calc';
import { nowInputs } from '../src/lib/sheet/date';
import { columnValues, filteredRows, matchesFilter, stepVisible, type ColumnFilter } from '../src/lib/sheet/filter';
import { applyReplace, findMatches, nextMatch, planReplace, type FindOptions } from '../src/lib/sheet/find';
import {
  deleteBrokenBook,
  isBroken,
  listBooks,
  makeBook,
  saveBook,
  type Kv,
  type StoreName,
} from '../src/lib/sheet/library';
import {
  addSheet,
  clearRect,
  columnTable,
  copyRect,
  currentRegion,
  dataRect,
  editText,
  enterValue,
  fillRect,
  getFormat,
  getRaw,
  growTable,
  newWorkbook,
  pasteArea,
  pasteBlock,
  setFormat,
  setRaw,
  tableAt,
  type Sheet,
  type Workbook,
} from '../src/lib/sheet/model';
import { parseNumberInput } from '../src/lib/sheet/numinput';
import { compareValues, sortRange, sortScope } from '../src/lib/sheet/sort';

/** Builds a one-sheet workbook by typing rows of input. */
function typed(rows: string[][]): Workbook {
  const wb = newWorkbook();
  typeRows(wb.sheets[0]!, rows);
  return wb;
}

function typeRows(sheet: Sheet, rows: string[][]): void {
  rows.forEach((line, r) => line.forEach((text, c) => enterValue(sheet, r, c, text)));
}

const column = (sheet: Sheet, col: number, rows: number): string[] =>
  Array.from({ length: rows }, (_, r) => getRaw(sheet, r, col));

const shown = (wb: Workbook, r: number, c: number): string => new Calc(wb).shown(0, r, c);

describe('sorting', () => {
  const table = (): Workbook =>
    typed([
      ['name', 'score', 'tenfold'],
      ['b', '2', '=B2*10'],
      ['a', '10', '=B3*10'],
      ['c', '', '=B4*10'],
      ['d', '2', '=B5*10'],
    ]);
  const area = { top: 0, left: 0, bottom: 4, right: 2 };

  it('orders numbers, then text, then booleans, with blanks always last', () => {
    const values: Value[] = [true, 'b', 10, null, 'a10', 'a2', 2, ''];
    expect([...values].sort((a, b) => compareValues(a, b))).toEqual([2, 10, 'a2', 'a10', 'b', true, null, '']);
    expect([...values].sort((a, b) => compareValues(a, b, true))).toEqual([true, 'b', 'a10', 'a2', 10, 2, null, '']);
    expect(['う', 'ア', 'い'].sort((a, b) => compareValues(a, b))).toEqual(['ア', 'い', 'う']);
  });

  it('keeps the heading and the order of equal rows, and moves formulas and formats along', () => {
    const wb = table();
    const sheet = wb.sheets[0]!;
    setFormat(sheet, 2, 1, '0.00');
    sortRange(wb, 0, area, 1, { descending: false, header: true });
    expect(column(sheet, 0, 5)).toEqual(['name', 'b', 'd', 'a', 'c']);
    expect(column(sheet, 2, 5)).toEqual(['tenfold', '=B2*10', '=B3*10', '=B4*10', '=B5*10']);
    expect([getFormat(sheet, 3, 1), getFormat(sheet, 2, 1)]).toEqual(['0.00', '']);
    expect([1, 2, 3, 4].map((r) => shown(wb, r, 2))).toEqual(['20', '20', '100', '0']);
  });

  it('sorts descending without disturbing equal rows', () => {
    const wb = table();
    sortRange(wb, 0, area, 1, { descending: true, header: true });
    expect(column(wb.sheets[0]!, 0, 5)).toEqual(['name', 'a', 'b', 'd', 'c']);
  });

  it('can sort the first row too', () => {
    const wb = typed([['3'], ['1'], ['2']]);
    sortRange(wb, 0, { top: 0, left: 0, bottom: 2, right: 0 }, 0, { descending: false, header: false });
    expect(column(wb.sheets[0]!, 0, 3)).toEqual(['1', '2', '3']);
  });

  it('takes the data for one cell and offers to take neighbors along', () => {
    const sheet = table().sheets[0]!;
    expect(dataRect(sheet)).toEqual(area);
    expect(sortScope(sheet, { top: 2, left: 1, bottom: 2, right: 1 })).toEqual({ rect: area, wider: null });
    expect(sortScope(sheet, { top: 0, left: 1, bottom: 99, right: 1 })).toEqual({
      rect: { top: 0, left: 1, bottom: 4, right: 1 },
      wider: area,
    });
    expect(sortScope(sheet, area)!.wider).toBeNull();
    expect(sortScope(newWorkbook().sheets[0]!, null)).toBeNull();
  });
});

describe('current region', () => {
  /** A1:G6, an empty row 7, then totals in D8 and D9. */
  const report = (): Workbook => {
    const wb = typed([
      ['a', 'b', 'c', 'd', 'e', 'f', 'g'],
      ...[5, 3, 1, 4, 2].map((n) => [`r${n}`, '', '', String(n), '', '', 'x']),
    ]);
    enterValue(wb.sheets[0]!, 7, 3, '=SUM(D2:D6)');
    enterValue(wb.sheets[0]!, 8, 3, '=AVERAGE(D2:D6)');
    return wb;
  };
  const table = { top: 0, left: 0, bottom: 5, right: 6 };

  it('is bounded by empty rows and columns, diagonals included', () => {
    const sheet = report().sheets[0]!;
    expect(currentRegion(sheet, { row: 2, col: 3 })).toEqual(table);
    expect(currentRegion(sheet, { row: 8, col: 3 })).toEqual({ top: 7, left: 3, bottom: 8, right: 3 });
    expect(currentRegion(sheet, { row: 20, col: 20 })).toBeNull();
    expect(currentRegion(newWorkbook().sheets[0]!, { row: 0, col: 0 })).toBeNull();
    const diagonal = typed([['1'], ['', '2'], ['', '', '3']]).sheets[0]!;
    expect(currentRegion(diagonal, { row: 0, col: 0 })).toEqual({ top: 0, left: 0, bottom: 2, right: 2 });
    // An empty cell beside the table belongs to the region, but is no line of the table.
    expect(currentRegion(sheet, { row: 0, col: 7 })).toEqual({ ...table, right: 7 });
    expect(tableAt(sheet, { row: 0, col: 7 })).toEqual(table);
    expect(columnTable(sheet, 20, 3)).toEqual(table);
    expect(columnTable(sheet, 0, 10)).toBeNull();
  });

  it('leaves the totals under the table alone when sorting', () => {
    const wb = report();
    const sheet = wb.sheets[0]!;
    const scope = sortScope(sheet, { top: 2, left: 3, bottom: 2, right: 3 })!;
    expect(scope).toEqual({ rect: table, wider: null });
    sortRange(wb, 0, scope.rect, 3, { descending: false, header: true });
    expect(column(sheet, 3, 9)).toEqual(['d', '1', '2', '3', '4', '5', '', '=SUM(D2:D6)', '=AVERAGE(D2:D6)']);
    expect([shown(wb, 7, 3), shown(wb, 8, 3)]).toEqual(['15', '3']);
  });

  it('grows a filtered table only over rows added directly below it', () => {
    const wb = report();
    const sheet = wb.sheets[0]!;
    expect(growTable(sheet, table)).toEqual(table);
    expect(growTable(sheet, { ...table, bottom: 3 })).toEqual(table);
    const columns = new Map<number, ColumnFilter>([[3, { kind: 'contains', text: '5' }]]);
    const hidden = filteredRows(growTable(sheet, table), columns, (r, c) => shown(wb, r, c));
    expect([...hidden]).toEqual([2, 3, 4, 5]);
    expect([getRaw(sheet, 7, 3), shown(wb, 7, 3)]).toEqual(['=SUM(D2:D6)', '15']);
  });
});

describe('percent cells', () => {
  it('are edited as percentages, and a bare number means percent', () => {
    const sheet = typed([['50%', '12.5%', '-7%']]).sheets[0]!;
    expect([0, 1, 2].map((c) => editText(sheet, 0, c))).toEqual(['50%', '12.5%', '-7%']);
    for (const [text, raw] of [['60', '0.6'], ['60%', '0.6'], ['0.5', '0.005'], ['1,200', '12'], ['abc', 'abc']]) {
      enterValue(sheet, 0, 0, text!);
      expect(getRaw(sheet, 0, 0)).toBe(raw);
    }
    enterValue(sheet, 0, 0, '=1/4');
    expect(editText(sheet, 0, 0)).toBe('=1/4');
  });

  it('keep every digit through editing', () => {
    const sheet = typed([['1%']]).sheets[0]!;
    for (const raw of ['0', '0.125', '0.07', '0.30000000000000004', '1e-9', '1e+30', '-12.34']) {
      setRaw(sheet, 0, 0, raw);
      enterValue(sheet, 0, 0, editText(sheet, 0, 0));
      expect(Number(getRaw(sheet, 0, 0))).toBe(Number(raw));
    }
  });

  it('do not divide pasted text', () => {
    const sheet = typed([['50%']]).sheets[0]!;
    pasteBlock(sheet, { top: 0, left: 0, bottom: 0, right: 0 }, [['0.25']]);
    expect(getRaw(sheet, 0, 0)).toBe('0.25');
  });
});

describe('filtering', () => {
  const wb = typed([
    ['fruit', 'count'],
    ['Apple', '1,200'],
    ['Orange', '5'],
    ['apple pie', ''],
  ]);
  const rect = { top: 0, left: 0, bottom: 3, right: 1 };
  const shownAt = (r: number, c: number): string => shown(wb, r, c);

  it('matches contained text without case, or unchecked values', () => {
    expect(matchesFilter('Apple pie', { kind: 'contains', text: 'PIE' })).toBe(true);
    expect(matchesFilter('', { kind: 'values', excluded: new Set(['']) })).toBe(false);
  });

  it('hides rows failing any column and changes nothing', () => {
    const before = structuredClone(wb);
    const columns = new Map<number, ColumnFilter>([[0, { kind: 'contains', text: 'apple' }]]);
    expect([...filteredRows(rect, columns, shownAt)]).toEqual([2]);
    columns.set(1, { kind: 'values', excluded: new Set(['1,200']) });
    expect([...filteredRows(rect, columns, shownAt)]).toEqual([1, 2]);
    expect(filteredRows(rect, new Map(), shownAt).size).toBe(0);
    expect(wb).toEqual(before);
  });

  it('lists the values of a column in sort order', () => {
    const calc = new Calc(wb);
    expect(columnValues(rect, 1, (r, c) => calc.value(0, r, c), shownAt)).toEqual(['5', '1,200', '']);
  });

  it('steps over hidden rows', () => {
    const hidden = new Set([1, 2, 9]);
    expect(stepVisible(0, 1, 10, hidden)).toBe(3);
    expect(stepVisible(3, -1, 10, hidden)).toBe(0);
    expect(stepVisible(8, 5, 10, hidden)).toBe(8);
    expect(stepVisible(0, -1, 10, hidden)).toBe(0);
  });

  it('copies, pastes and clears only the visible rows', () => {
    const sheet = typed([['=B1'], ['hidden'], ['=B3']]).sheets[0]!;
    const hidden = new Set([1]);
    const clip = copyRect(sheet, { top: 0, left: 0, bottom: 2, right: 0 }, hidden);
    expect([clip.cells, clip.rows]).toEqual([[['=B1'], ['=B3']], [0, 2]]);
    const target = { top: 5, left: 0, bottom: 5, right: 0 };
    expect(pasteArea(target, clip.cells)).toEqual({ top: 5, left: 0, bottom: 6, right: 0 });
    pasteBlock(sheet, target, clip.cells, clip.origin, clip.formats, clip.rows);
    expect([getRaw(sheet, 5, 0), getRaw(sheet, 6, 0)]).toEqual(['=B6', '=B7']);
    clearRect(sheet, { top: 0, left: 0, bottom: 2, right: 0 }, false, hidden);
    expect(column(sheet, 0, 3)).toEqual(['', 'hidden', '']);
  });
});

describe('search and replace', () => {
  const book = (): Workbook => {
    const wb = typed([
      ['Apple', '=A1&" pie"'],
      ['apple tart', "'0012"],
    ]);
    typeRows(addSheet(wb, 'Other'), [['APPLE']]);
    wb.active = 0;
    return wb;
  };
  const options = (query: string, more: Partial<FindOptions> = {}): FindOptions => ({
    query,
    matchCase: false,
    wholeCell: false,
    formulas: false,
    ...more,
  });
  const places = (wb: Workbook, o: FindOptions, sheets = [0, 1]): string[] =>
    findMatches(wb, o, sheets).map((m) => `${m.sheet}:${m.row},${m.col}`);

  it('searches shown values or formulas, in one sheet or all', () => {
    const wb = book();
    expect(places(wb, options('apple'))).toEqual(['0:0,0', '0:0,1', '0:1,0', '1:0,0']);
    expect(places(wb, options('apple'), [0])).toHaveLength(3);
    expect(places(wb, options('apple', { matchCase: true }))).toEqual(['0:1,0']);
    expect(places(wb, options('apple', { wholeCell: true }))).toEqual(['0:0,0', '1:0,0']);
    expect(places(wb, options('A1'))).toEqual([]);
    expect(places(wb, options('A1', { formulas: true }))).toEqual(['0:0,1']);
    expect(places(wb, options(''))).toEqual([]);
    expect(places(wb, options('a.p'))).toEqual([]);
    expect(findMatches(wb, options('apple'), [0], (_, row) => row === 0)).toHaveLength(1);
  });

  it('goes around in both directions', () => {
    const matches = findMatches(book(), options('apple'), [0, 1]);
    expect(nextMatch(matches, matches[0]!, 1)).toBe(1);
    expect(nextMatch(matches, matches[3]!, 1)).toBe(0);
    expect(nextMatch(matches, matches[0]!, -1)).toBe(3);
    expect(nextMatch([], matches[0]!, 1)).toBe(-1);
  });

  it('leaves formulas alone unless searching formulas', () => {
    const wb = book();
    const plan = planReplace(wb, options('apple'), 'pear', findMatches(wb, options('apple'), [0, 1]));
    expect(plan.skipped).toBe(1);
    expect(plan.changes.map((c) => c.text)).toEqual(['pear', 'pear tart', 'pear']);
    applyReplace(wb, plan.changes);
    expect(shown(wb, 0, 1)).toBe('pear pie');

    const inFormulas = options('pie', { formulas: true });
    applyReplace(wb, planReplace(wb, inFormulas, 'cake', findMatches(wb, inFormulas, [0])).changes);
    expect(getRaw(wb.sheets[0]!, 0, 1)).toBe('=A1&" cake"');
  });

  it('edits the stored value, never the formatted look', () => {
    const wb = typed([['1,200']]);
    const o = options('1,200');
    const matches = findMatches(wb, o, [0]);
    expect(matches).toHaveLength(1);
    expect(planReplace(wb, o, '5', matches)).toEqual({ changes: [], skipped: 1 });
  });

  it('keeps leading zeros and takes the replacement literally', () => {
    const wb = typed([["'0012", '090-12', 'a tart']]);
    const run = (query: string, replacement: string): void => {
      const o = options(query);
      applyReplace(wb, planReplace(wb, o, replacement, findMatches(wb, o, [0])).changes);
    };
    run('12', '34');
    run('-', '');
    run('tart', '$&');
    expect([0, 1, 2].map((c) => shown(wb, 0, c))).toEqual(['0034', '09034', 'a $&']);
  });
});

describe('typed numbers', () => {
  it('reads percentages, thousands separators and yen', () => {
    const yen = '"¥"#,##0;-"¥"#,##0';
    expect(parseNumberInput('50%')).toEqual({ value: '0.5', format: '0%' });
    expect(parseNumberInput('12.5%')).toEqual({ value: '0.125', format: '0.00%' });
    expect(parseNumberInput(' -7 % ')).toEqual({ value: '-0.07', format: '0%' });
    expect(parseNumberInput('1,200')).toEqual({ value: '1200', format: '#,##0' });
    expect(parseNumberInput('1,234,567.5')).toEqual({ value: '1234567.5', format: '#,##0.00' });
    expect(parseNumberInput('¥1,200')).toEqual({ value: '1200', format: yen });
    expect(parseNumberInput('-¥300')).toEqual({ value: '-300', format: yen });
    expect(parseNumberInput('￥5')).toEqual({ value: '5', format: yen });
  });

  it('leaves everything else as typed', () => {
    const others = ['1200', '1,20', '12,3456', '001,200', '%', '¥', 'abc%', '1.2.3%', '-¥-1', '1,000,000,000,000,001'];
    for (const text of others) expect([text, parseNumberInput(text)]).toEqual([text, null]);
  });

  it('stores numbers with a format, except in text cells or over a chosen format', () => {
    const wb = newWorkbook();
    const sheet = wb.sheets[0]!;
    setFormat(sheet, 1, 0, '@');
    setFormat(sheet, 2, 0, '0.00');
    typeRows(sheet, [['50%', '=A1*2'], ['50%'], ['1,200']]);
    expect([getRaw(sheet, 0, 0), shown(wb, 0, 0), shown(wb, 0, 1)]).toEqual(['0.5', '50%', '1']);
    expect([getRaw(sheet, 1, 0), shown(wb, 1, 0)]).toEqual(['50%', '50%']);
    expect([getRaw(sheet, 2, 0), shown(wb, 2, 0)]).toEqual(['1200', '1200.00']);
  });
});

describe('filling', () => {
  it('copies down and right with shifted formulas', () => {
    const sheet = typed([['1', '=A1*2']]).sheets[0]!;
    fillRect(sheet, { top: 0, left: 0, bottom: 2, right: 1 }, 'row');
    expect(column(sheet, 1, 3)).toEqual(['=A1*2', '=A2*2', '=A3*2']);
    fillRect(sheet, { top: 0, left: 1, bottom: 0, right: 2 }, 'col');
    expect(getRaw(sheet, 0, 2)).toBe('=B1*2');
  });

  it('takes the line before a single one and passes over hidden rows', () => {
    const sheet = typed([['x'], ['keep'], ['']]).sheets[0]!;
    fillRect(sheet, { top: 2, left: 0, bottom: 2, right: 0 }, 'row', new Set([1]));
    expect(column(sheet, 0, 3)).toEqual(['x', 'keep', 'x']);
    fillRect(sheet, { top: 0, left: 0, bottom: 0, right: 0 }, 'row');
    expect(getRaw(sheet, 0, 0)).toBe('x');
  });

  it('types the date and time of this machine', () => {
    expect(nowInputs(new Date(2026, 11, 11, 9, 5))).toEqual({ date: '2026-12-11', time: '9:05' });
  });
});

describe('text encoding', () => {
  it('reads Shift_JIS when the bytes are not UTF-8', () => {
    const bytes = new Uint8Array([0x93, 0xfa, 0x96, 0x7b, 0x2c, 0x83, 0x65, 0x83, 0x58, 0x83, 0x67, 0x0d, 0x0a]);
    expect(decodeText(bytes)).toEqual({ text: '日本,テスト\r\n', encoding: 'shift_jis' });
  });

  it('reads UTF-8 with or without a BOM', () => {
    const encode = (text: string): Uint8Array => new TextEncoder().encode(text);
    expect(decodeText(encode('﻿日本'))).toEqual({ text: '日本', encoding: 'utf-8' });
    expect(decodeText(encode('a,b'))).toEqual({ text: 'a,b', encoding: 'utf-8' });
  });
});

describe('damaged books', () => {
  it('are removed only while they cannot be read', async () => {
    const data: Record<StoreName, Map<string, unknown>> = { workbooks: new Map(), meta: new Map(), state: new Map() };
    let failing = false;
    const kv: Kv = {
      async get(store, key) {
        if (failing) throw new Error('quota');
        return structuredClone(data[store].get(key));
      },
      async values(store) {
        return structuredClone([...data[store].values()]);
      },
      async write(writes) {
        for (const w of writes) {
          if (w.value === undefined) data[w.store].delete(w.key);
          else data[w.store].set(w.key, structuredClone(w.value));
        }
      },
    };
    const good = makeBook('Good');
    const bad = makeBook('Bad');
    await saveBook(kv, good);
    await saveBook(kv, bad);
    data.workbooks.set(bad.meta.id, { version: 99 });

    expect(await isBroken(kv, good.meta.id)).toBe(false);
    expect(await deleteBrokenBook(kv, good.meta.id)).toBe(false);
    failing = true;
    await expect(deleteBrokenBook(kv, bad.meta.id)).rejects.toThrow('quota');
    failing = false;
    expect(await deleteBrokenBook(kv, bad.meta.id)).toBe(true);
    expect((await listBooks(kv)).map((m) => m.name)).toEqual(['Good']);
  });
});
