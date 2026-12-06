// All names and values here are fictional.
import { PGlite } from '@electric-sql/pglite';
import initSqlJs from 'sql.js';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { exportCsv, exportSql } from '../src/lib/export';
import { clearDatabase, importCsv, importSql } from '../src/lib/import';
import { importSqlite } from '../src/lib/import-sqlite';
import { layout } from '../src/lib/layout';
import { runSql } from '../src/lib/query';
import { ReferencedError, allRows, browse, deleteRow, insertRow, undoChange, updateRow } from '../src/lib/rows';
import { readSchema, type Table } from '../src/lib/schema';

const DUMP = `
SET statement_timeout = 0;
SET some_future_setting = 0;
SELECT pg_catalog.set_config('search_path', '', false);
CREATE TABLE public.authors (id integer NOT NULL, name character varying(20) NOT NULL, active boolean);
ALTER TABLE public.authors OWNER TO nobody_here;
CREATE TABLE public.books (id serial, author_id integer, title text, meta jsonb);
CREATE TABLE public.notes (id integer PRIMARY KEY, author_id integer);
COPY public.authors (id, name, active) FROM stdin;
1\tAoi Example\tt
2\tBen Sample\t\\N
\\.
INSERT INTO public.books (author_id, title, meta) VALUES (1, 'First; Book', '{"pages": 10}');
SELECT pg_catalog.setval('public.books_id_seq', 1, true);
ALTER TABLE ONLY public.authors ADD CONSTRAINT authors_pkey PRIMARY KEY (id);
ALTER TABLE ONLY public.books ADD CONSTRAINT books_pkey PRIMARY KEY (id);
ALTER TABLE ONLY public.books ADD CONSTRAINT books_author FOREIGN KEY (author_id) REFERENCES public.authors(id);
ALTER TABLE ONLY public.notes ADD CONSTRAINT notes_author FOREIGN KEY (author_id) REFERENCES public.authors(id) ON DELETE CASCADE;
GRANT ALL ON TABLE public.authors TO nobody_here;
`;

let db: PGlite;
let schema: Table[];
const table = (name: string): Table => schema.find((t) => t.name === name)!;
const options = { page: 0, pageSize: 10, filter: '', filterColumn: null, sort: null };

beforeEach(async () => {
  db = new PGlite();
  const report = await importSql(db, DUMP);
  expect(report.errors).toEqual([]);
  schema = await readSchema(db);
});

afterEach(async () => {
  await db.close();
});

describe('schema', () => {
  it('reads columns, types, keys and relations', () => {
    expect(schema.map((t) => t.name)).toEqual(['authors', 'books', 'notes']);
    expect(table('authors').columns[1]).toMatchObject({ name: 'name', type: 'character varying(20)', notNull: true });
    expect(table('authors').primaryKey).toEqual(['id']);
    expect(table('books').foreignKeys[0]).toMatchObject({
      columns: ['author_id'],
      refTable: 'authors',
      refColumns: ['id'],
    });
    const diagram = layout(schema);
    expect(diagram.edges).toHaveLength(2);
    expect(diagram.boxes[0]!.table.name).toBe('authors');
  });
});

describe('browse', () => {
  it('pages, filters literally and sorts', async () => {
    const sorted = await browse(db, table('authors'), { ...options, pageSize: 1, sort: { column: 'id', dir: 'desc' } });
    expect(sorted.total).toBe(2);
    expect(sorted.rows).toEqual([{ id: '2', name: 'Ben Sample', active: null }]);
    expect((await browse(db, table('authors'), { ...options, filter: 'aoi' })).total).toBe(1);
    expect((await browse(db, table('authors'), { ...options, filter: '%' })).total).toBe(0);
  });
});

describe('row editing', () => {
  const authors = () => allRows(db, table('authors'));

  it('inserts, updates, deletes and undoes each', async () => {
    const original = await authors();
    const inserted = await insertRow(db, table('authors'), { id: '3', name: 'Chi Fiction', active: 'false' });
    const rows = await authors();
    const updated = await updateRow(db, schema, table('authors'), rows[2]!, { name: 'Chi Renamed', active: null });
    expect((await authors())[2]).toEqual({ id: '3', name: 'Chi Renamed', active: null });
    const deleted = await deleteRow(db, schema, table('authors'), (await authors())[2]!);
    expect(await authors()).toEqual(original);
    await undoChange(db, schema, deleted);
    await undoChange(db, schema, updated);
    expect(await authors()).toEqual(rows);
    await undoChange(db, schema, inserted);
    expect(await authors()).toEqual(original);
  });

  it('rejects text that is too long instead of truncating it', async () => {
    const row = (await authors())[0]!;
    await expect(updateRow(db, schema, table('authors'), row, { name: 'x'.repeat(21) })).rejects.toThrow();
  });

  it('blocks a delete that would cascade', async () => {
    await db.exec('INSERT INTO notes VALUES (1, 2)');
    const row = (await authors())[1]!;
    await expect(deleteRow(db, schema, table('authors'), row)).rejects.toBeInstanceOf(ReferencedError);
    expect(await authors()).toHaveLength(2);
  });

  it('changes only one of two identical rows without a primary key', async () => {
    await db.exec("CREATE TABLE logs (msg text); INSERT INTO logs VALUES ('same'), ('same')");
    schema = await readSchema(db);
    const change = await updateRow(db, schema, table('logs'), { msg: 'same' }, { msg: 'other' });
    expect((await allRows(db, table('logs'))).map((r) => r.msg).sort()).toEqual(['other', 'same']);
    await undoChange(db, schema, change);
    expect((await allRows(db, table('logs'))).map((r) => r.msg)).toEqual(['same', 'same']);
  });
});

describe('round trips', () => {
  it('restores an exported SQL dump', async () => {
    const dump = await exportSql(db);
    const copy = new PGlite();
    try {
      expect((await importSql(copy, dump)).errors).toEqual([]);
      const restored = await readSchema(copy);
      expect(restored).toEqual(schema);
      for (const [i, t] of restored.entries()) expect(await allRows(copy, t)).toEqual(await allRows(db, schema[i]!));
    } finally {
      await copy.close();
    }
  });

  it('keeps values through CSV export and import', async () => {
    await db.exec(`CREATE TABLE items (code text, qty bigint, memo text);
      INSERT INTO items VALUES ('007', 9007199254740993, E'a,"b"\\nc'), ('010', NULL, '')`);
    schema = await readSchema(db);
    const csv = await exportCsv(db, table('items'));
    const name = await importCsv(db, 'items.csv', csv);
    expect(name).toBe('items_2');
    schema = await readSchema(db);
    expect(table(name).columns.map((c) => c.type)).toEqual(['text', 'bigint', 'text']);
    expect(await allRows(db, table(name))).toEqual(await allRows(db, table('items')));
  });

  it('shows SQL results and errors', async () => {
    const [result] = await runSql(db, 'SELECT id, name FROM authors ORDER BY id LIMIT 1');
    expect(result).toMatchObject({ columns: ['id', 'name'], rows: [['1', 'Aoi Example']] });
    await expect(runSql(db, 'SELECT * FROM missing')).rejects.toThrow(/missing/);
  });

  it('clears everything', async () => {
    await clearDatabase(db);
    expect(await readSchema(db)).toEqual([]);
  });
});

describe('SQLite import', () => {
  it('converts tables, keys, relations and large integers', async () => {
    const sqlJs = await initSqlJs();
    const source = new sqlJs.Database();
    source.run(`CREATE TABLE shops (id INTEGER PRIMARY KEY, name TEXT NOT NULL);
      CREATE TABLE stock (sku TEXT, shop_id INTEGER REFERENCES shops, big INTEGER, data BLOB);
      INSERT INTO shops VALUES (5, 'Imaginary Store');
      INSERT INTO stock VALUES ('A-1', 5, 9007199254740993, x'00ff');`);
    const bytes = source.export();
    source.close();

    await clearDatabase(db);
    expect((await importSqlite(db, sqlJs, bytes)).errors).toEqual([]);
    schema = await readSchema(db);
    expect(table('stock').foreignKeys[0]).toMatchObject({ refTable: 'shops', refColumns: ['id'] });
    expect(await allRows(db, table('stock'))).toEqual([
      { sku: 'A-1', shop_id: '5', big: '9007199254740993', data: '\\x00ff' },
    ]);
    const added = await insertRow(db, table('shops'), { name: 'Second' });
    expect(added.kind === 'insert' && added.row.id).toBe('6');
  });
});
