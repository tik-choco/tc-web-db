// All names and values here are fictional.
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { axisLayout } from '../src/lib/sheet/axis';
import { backupFileName, parseBackup, writeBackup } from '../src/lib/sheet/backup';
import {
  LEGACY_BOOK_ID,
  addBooks,
  deleteBook,
  listBooks,
  loadBook,
  openLibrary,
  planMigration,
  saveBook,
  setLastBook,
  uniqueBookName,
  type Kv,
  type StoreName,
} from '../src/lib/sheet/library';
import {
  deleteLines,
  getSize,
  insertLines,
  newWorkbook,
  setRaw,
  setSize,
  type Workbook,
} from '../src/lib/sheet/model';
import { createSaver, type SaveState } from '../src/lib/sheet/saver';
import { readXlsx, writeXlsx } from '../src/lib/sheet/xlsx';

/** Storage in memory, with the same all-or-nothing writes as IndexedDB. */
function memory() {
  const data: Record<StoreName, Map<string, unknown>> = { workbooks: new Map(), meta: new Map(), state: new Map() };
  const flags = { failReads: false, failWrites: false };
  const guard = (fail: boolean): void => {
    if (fail) throw new Error('quota');
  };
  const kv: Kv = {
    async get(store, key) {
      guard(flags.failReads);
      return structuredClone(data[store].get(key));
    },
    async values(store) {
      guard(flags.failReads);
      return structuredClone([...data[store].values()]);
    },
    async write(writes) {
      guard(flags.failWrites);
      const copies = writes.map((w) => structuredClone(w));
      for (const w of copies) {
        if (w.value === undefined) data[w.store].delete(w.key);
        else data[w.store].set(w.key, w.value);
      }
    },
  };
  return { kv, data, flags };
}

const label = (n: number): string => `Book${n}`;

function sample(text = 'apple'): Workbook {
  const wb = newWorkbook();
  setRaw(wb.sheets[0]!, 0, 0, text);
  return wb;
}

describe('book library', () => {
  it('creates a first book and reopens the last one', async () => {
    const { kv } = memory();
    const first = await openLibrary(kv, label, 1);
    expect(first.book.meta.name).toBe('Book1');
    const [second] = await addBooks(kv, [{ name: 'Stock', wb: sample() }], 2);
    expect((await openLibrary(kv, label)).book.meta.id).toBe(first.book.meta.id);
    await setLastBook(kv, second!.meta.id);
    expect((await openLibrary(kv, label)).book.wb.sheets[0]!.cells).toEqual({ '0,0': 'apple' });
    expect((await listBooks(kv)).map((m) => m.name)).toEqual(['Stock', 'Book1']);
  });

  it('imports the old single record and keeps it', async () => {
    const { kv, data } = memory();
    const old = sample();
    data.workbooks.set('default', old);
    const opened = await openLibrary(kv, label, 5);
    expect(opened.book.meta).toEqual({ id: LEGACY_BOOK_ID, name: 'Book1', createdAt: 5, updatedAt: 5 });
    expect(opened.book.wb).toEqual(old);
    expect(data.workbooks.get('default')).toEqual(old);
    // Edits are not overwritten by a second run, and a deleted book does not return.
    await saveBook(kv, { meta: opened.book.meta, wb: sample('edited') });
    expect((await openLibrary(kv, label)).book.wb.sheets[0]!.cells['0,0']).toBe('edited');
    await deleteBook(kv, LEGACY_BOOK_ID);
    expect((await openLibrary(kv, label)).book.meta.id).not.toBe(LEGACY_BOOK_ID);
    expect(await listBooks(kv)).toHaveLength(1);
  });

  it('replaces the last book in one step', async () => {
    const { kv, flags } = memory();
    const { book } = await openLibrary(kv, label);
    const replacement = { meta: { ...book.meta, id: 'next' }, wb: newWorkbook() };
    flags.failWrites = true;
    await expect(deleteBook(kv, book.meta.id, replacement)).rejects.toThrow();
    expect((await listBooks(kv)).map((m) => m.id)).toEqual([book.meta.id]);
    flags.failWrites = false;
    await deleteBook(kv, book.meta.id, replacement);
    expect((await listBooks(kv)).map((m) => [m.id, m.name])).toEqual([['next', 'Book1']]);
  });

  it('shows the old data when it cannot be migrated yet', async () => {
    const { kv, data, flags } = memory();
    data.workbooks.set('default', sample());
    flags.failWrites = true;
    const opened = await openLibrary(kv, label);
    expect(opened.unsaved).toBe(true);
    expect(opened.error).toBeInstanceOf(Error);
    expect(opened.book.wb.sheets[0]!.cells['0,0']).toBe('apple');
    expect(data.meta.size).toBe(0);
    expect(data.state.size).toBe(0);
    // Saved later under the same id, it is not imported over again.
    flags.failWrites = false;
    await saveBook(kv, { meta: opened.book.meta, wb: sample('newer') });
    expect((await openLibrary(kv, label)).book.wb.sheets[0]!.cells['0,0']).toBe('newer');
    expect(await listBooks(kv)).toHaveLength(1);
  });

  it('never writes over unreadable data', async () => {
    const { kv, data } = memory();
    data.workbooks.set('default', { broken: true });
    const opened = await openLibrary(kv, label);
    expect(opened.legacyUnreadable).toBe(true);
    expect(data.workbooks.get('default')).toEqual({ broken: true });
    data.workbooks.set(opened.book.meta.id, 'garbage');
    const next = await openLibrary(kv, label);
    expect(next.unreadable).toEqual(['Book1']);
    expect(next.book.meta.id).not.toBe(opened.book.meta.id);
    expect(data.workbooks.get(opened.book.meta.id)).toBe('garbage');
  });

  it('works in memory when storage cannot be read', async () => {
    const { kv, flags } = memory();
    flags.failReads = true;
    const opened = await openLibrary(kv, label);
    expect(opened.error).toBeInstanceOf(Error);
    expect(opened.unsaved).toBe(false);
  });

  it('decides what to migrate', () => {
    expect(planMigration(undefined, false, false, 'B', 1).kind).toBe('none');
    expect(planMigration(sample(), true, false, 'B', 1).kind).toBe('none');
    expect(planMigration(sample(), false, true, 'B', 1).kind).toBe('mark');
    expect(planMigration({}, false, false, 'B', 1).kind).toBe('unreadable');
    expect(planMigration(sample(), false, false, 'B', 1).kind).toBe('import');
  });

  it('adds books beside existing ones under free names', async () => {
    expect(uniqueBookName(['A', 'a (2)'], 'A')).toBe('A (3)');
    expect(uniqueBookName([], 'x'.repeat(200))).toHaveLength(100);
    const { kv } = memory();
    await addBooks(kv, [{ name: 'A', wb: sample('1') }]);
    const added = await addBooks(kv, [
      { name: 'A', wb: sample('2') },
      { name: 'A', wb: sample('3') },
    ]);
    expect(added.map((b) => b.meta.name)).toEqual(['A (2)', 'A (3)']);
    expect(await listBooks(kv)).toHaveLength(3);
    expect((await loadBook(kv, added[0]!.meta.id))!.wb.sheets[0]!.cells['0,0']).toBe('2');
  });
});

describe('backup', () => {
  const books = (): Parameters<typeof writeBackup>[0] => {
    const wb = sample();
    setSize(wb.sheets[0]!, 'col', 1, 180);
    setSize(wb.sheets[0]!, 'row', 3, 50);
    return [{ name: 'Stock', createdAt: 1, updatedAt: 2, wb }];
  };

  it('round-trips', () => {
    const text = writeBackup(books(), new Date(Date.UTC(2030, 0, 2)));
    expect(JSON.parse(text)).toMatchObject({ format: 'tc-db-backup', version: 1, exportedAt: '2030-01-02T00:00:00.000Z' });
    const read = parseBackup(text);
    expect(read[0]!.name).toBe('Stock');
    expect(read[0]!.wb.sheets[0]!.colWidths).toEqual({ 1: 180 });
    expect(read[0]!.wb.sheets[0]!.rowHeights).toEqual({ 3: 50 });
    expect(read[0]!.wb.sheets[0]!.cells).toEqual({ '0,0': 'apple' });
    expect(backupFileName(new Date(2030, 0, 2))).toBe('tc-db-backup-20300102.json');
  });

  it('rejects anything wrong, even in a later book', () => {
    const good = writeBackup(books());
    // Each change is made to the second of two books.
    const broken = (change: (data: any, second: any) => void): string => {
      const data = JSON.parse(good);
      data.books.push(structuredClone(data.books[0]));
      change(data, data.books[1]);
      return JSON.stringify(data);
    };
    expect(parseBackup(broken(() => {}))).toHaveLength(2);
    for (const text of [
      'not json',
      '[]',
      broken((d) => (d.format = 'other')),
      broken((d) => (d.version = 2)),
      broken((d) => (d.books = [])),
      broken((_, b) => (b.name = '')),
      broken((_, b) => (b.workbook.sheets = [])),
      broken((_, b) => (b.workbook.active = 5)),
      broken((_, b) => (b.workbook.sheets[0].cells['0,1'] = 3)),
      broken((_, b) => (b.workbook.sheets[0].cells['x'] = 'a')),
      broken((_, b) => (b.workbook.sheets[0].rows = -1)),
      broken((_, b) => (b.workbook.sheets[0].colWidths = [1])),
    ]) {
      expect(() => parseBackup(text), text.slice(0, 80)).toThrow('Invalid backup');
    }
  });
});

describe('column widths and row heights', () => {
  it('keeps only sizes that differ from the default, within limits', () => {
    const sheet = newWorkbook().sheets[0]!;
    setSize(sheet, 'col', 0, 5);
    setSize(sheet, 'col', 1, 100);
    setSize(sheet, 'row', 0, 9999);
    expect(sheet.colWidths).toEqual({ 0: 24 });
    expect(getSize(sheet, 'row', 0)).toBe(600);
    setSize(sheet, 'col', 0, null);
    expect(sheet).not.toHaveProperty('colWidths');
  });

  it('moves with inserted and deleted lines', () => {
    const wb = newWorkbook();
    const sheet = wb.sheets[0]!;
    setSize(sheet, 'col', 0, 50);
    setSize(sheet, 'col', 2, 200);
    setSize(sheet, 'row', 5, 60);
    insertLines(wb, sheet, 'col', 1, 2);
    expect(sheet.colWidths).toEqual({ 0: 50, 4: 200 });
    expect(sheet.rowHeights).toEqual({ 5: 60 });
    deleteLines(wb, sheet, 'col', 0, 1);
    expect(sheet.colWidths).toEqual({ 3: 200 });
    deleteLines(wb, sheet, 'row', 5, 1);
    expect(sheet).not.toHaveProperty('rowHeights');
  });

  it('finds positions by cumulative size', () => {
    const axis = axisLayout(10, { 1: 50, 3: 5, 49_000: 100 });
    expect([0, 1, 2, 3, 4, 5].map(axis.offset)).toEqual([0, 10, 60, 70, 75, 85]);
    expect(axis.offset(50_000)).toBe(500_000 + 40 - 5 + 90);
    expect([0, 9, 10, 59, 60, 70, 74, 75].map((p) => axis.indexAt(p, 50_000))).toEqual([0, 0, 1, 1, 2, 3, 3, 4]);
    expect(axis.indexAt(-1, 50_000)).toBe(0);
    expect(axis.indexAt(1e9, 50_000)).toBe(49_999);
    for (const line of [48_999, 49_000, 49_001]) expect(axis.indexAt(axis.offset(line), 50_000)).toBe(line);
  });

  it('round-trips through XLSX', () => {
    const wb = sample();
    const sheet = wb.sheets[0]!;
    setSize(sheet, 'col', 0, 24);
    setSize(sheet, 'col', 1, 137);
    setSize(sheet, 'col', 30, 1000);
    setSize(sheet, 'row', 0, 41);
    setSize(sheet, 'row', 150, 600);
    const bytes = writeXlsx(wb);
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!);
    expect(xml).toContain('<cols><col min="1" max="1" width="2.7143" customWidth="1"/>');
    expect(xml).toContain('<row r="1" ht="30.75" customHeight="1">');
    const back = readXlsx(bytes).sheets[0]!;
    expect(back.colWidths).toEqual(sheet.colWidths);
    expect(back.rowHeights).toEqual(sheet.rowHeights);
    expect(back.rows).toBeGreaterThanOrEqual(151);
    expect(back.cols).toBeGreaterThanOrEqual(31);
  });

  it('reads widths as Excel writes them', () => {
    const xlsx = zipSync({
      'xl/workbook.xml': strToU8(`<workbook><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      'xl/_rels/workbook.xml.rels': strToU8(
        `<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>`,
      ),
      'xl/worksheets/sheet1.xml': strToU8(
        `<worksheet><cols><col min="2" max="3" width="20" customWidth="1"/><col min="27" max="16384" width="9" style="1"/></cols>` +
          `<sheetData><row r="1" ht="15"><c r="A1"><v>1</v></c></row><row r="2" ht="30" customHeight="true"/></sheetData></worksheet>`,
      ),
    });
    const sheet = readXlsx(xlsx).sheets[0]!;
    expect(sheet.colWidths).toEqual({ 1: 145, 2: 145 });
    expect(sheet.rowHeights).toEqual({ 1: 40 });
    expect(sheet.cols).toBe(26);
  });
});

describe('saving', () => {
  afterEach(() => vi.useRealTimers());

  it('debounces and reports unsaved work', async () => {
    vi.useFakeTimers();
    const write = vi.fn(async () => {});
    const states: SaveState[] = [];
    const saver = createSaver(write, (s) => states.push(s));
    saver.touch();
    saver.touch();
    expect(saver.dirty()).toBe(true);
    await vi.advanceTimersByTimeAsync(400);
    expect(write).toHaveBeenCalledTimes(1);
    expect(saver.dirty()).toBe(false);
    expect(states.at(-1)).toBe('saved');
  });

  it('stays dirty after a failure and saves on retry', async () => {
    let fail = true;
    const saver = createSaver(
      async () => {
        if (fail) throw new Error('quota');
      },
      () => {},
    );
    saver.touch();
    expect(await saver.flush()).toBe(false);
    expect(saver.dirty()).toBe(true);
    fail = false;
    expect(await saver.flush()).toBe(true);
    expect(saver.dirty()).toBe(false);
  });

  it('also saves changes made while a save is running', async () => {
    let release = (): void => {};
    let calls = 0;
    const saver = createSaver(
      () => (++calls === 1 ? new Promise<void>((resolve) => (release = resolve)) : Promise.resolve()),
      () => {},
    );
    saver.touch();
    const done = saver.flush();
    await Promise.resolve();
    saver.touch();
    release();
    expect(await done).toBe(true);
    expect(calls).toBe(2);
  });
});
