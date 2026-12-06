import type { PGlite, Transaction } from '@electric-sql/pglite';
import { qualified, quoteIdent } from './ident';
import type { Column, Table } from './schema';

/** All values are PostgreSQL text representations, so nothing is lost in JavaScript types. */
export type Row = Record<string, string | null>;

export interface BrowseOptions {
  page: number;
  pageSize: number;
  filter: string;
  filterColumn: string | null;
  sort: { column: string; dir: 'asc' | 'desc' } | null;
}

export type Change =
  | { kind: 'insert'; table: Table; row: Row }
  | { kind: 'update'; table: Table; before: Row; after: Row }
  | { kind: 'delete'; table: Table; row: Row };

/** The change would silently alter other rows, which undo could not restore. */
export class ReferencedError extends Error {
  readonly table: string;
  constructor(table: string) {
    super(`Rows in ${table} reference this row and would change with it`);
    this.table = table;
  }
}

const selectList = (table: Table, alias: string): string =>
  table.columns.map((c) => `${alias}.${quoteIdent(c.name)}::text AS ${quoteIdent(c.name)}`).join(', ');

const column = (table: Table, name: string): Column => {
  const found = table.columns.find((c) => c.name === name);
  if (!found) throw new Error(`Unknown column: ${name}`);
  return found;
};

const UNSORTABLE = /^(json|xml|point|line|lseg|box|path|polygon|circle)(\[\])?$/;

export async function browse(db: PGlite, table: Table, o: BrowseOptions): Promise<{ rows: Row[]; total: number }> {
  const from = `FROM ${qualified(table)} AS _t`;
  const params: string[] = [];
  let where = '';
  if (o.filter) {
    const targets = o.filterColumn ? [column(table, o.filterColumn)] : table.columns;
    if (targets.length) {
      params.push(`%${o.filter.replace(/[\\%_]/g, '\\$&')}%`);
      where = ` WHERE ${targets.map((c) => `_t.${quoteIdent(c.name)}::text ILIKE $1::text`).join(' OR ')}`;
    }
  }
  const order = (name: string, dir: string): string => {
    const text = UNSORTABLE.test(column(table, name).castType) ? '::text' : '';
    return `_t.${quoteIdent(name)}${text} ${dir}`;
  };
  const orderBy = [
    ...(o.sort ? [order(o.sort.column, o.sort.dir === 'desc' ? 'DESC' : 'ASC')] : table.primaryKey.map((c) => order(c, 'ASC'))),
    '_t.tableoid',
    '_t.ctid',
  ].join(', ');

  const count = await db.query<{ n: string }>(`SELECT count(*)::text AS n ${from}${where}`, params);
  const limit = Math.max(1, Math.trunc(o.pageSize));
  const offset = Math.max(0, Math.trunc(o.page)) * limit;
  const result = await db.query<Row>(
    `SELECT ${selectList(table, '_t')} ${from}${where} ORDER BY ${orderBy} LIMIT ${limit} OFFSET ${offset}`,
    params,
  );
  return { rows: result.rows, total: Number(count.rows[0]!.n) };
}

/** Parameters are always sent as text and converted by PostgreSQL. */
const bind = (params: (string | null)[], value: string | null): string => {
  params.push(value);
  return `$${params.length}::text`;
};

/** Targets exactly one row: by primary key, or by every column when there is none. */
function target(table: Table, row: Row, params: (string | null)[]): string {
  const keys = table.primaryKey.length ? table.primaryKey : table.columns.map((c) => c.name);
  const conditions = keys.map((name) => {
    const value = row[name] ?? null;
    return table.primaryKey.length && value !== null
      ? `_t.${quoteIdent(name)} = ${bind(params, value)}::${column(table, name).castType}`
      : `_t.${quoteIdent(name)}::text IS NOT DISTINCT FROM ${bind(params, value)}`;
  });
  return `(_x.tableoid, _x.ctid) = (SELECT _t.tableoid, _t.ctid FROM ${qualified(table)} AS _t
          WHERE ${conditions.join(' AND ') || 'true'} LIMIT 1)`;
}

const one = (rows: Row[]): Row => {
  if (rows.length !== 1) throw new Error('The row no longer exists');
  return rows[0]!;
};

async function assertNoSideEffects(
  tx: Transaction,
  schema: Table[],
  table: Table,
  row: Row,
  changed: string[] | null,
): Promise<void> {
  for (const child of schema) {
    for (const fk of child.foreignKeys) {
      if (fk.refSchema !== table.schema || fk.refTable !== table.name) continue;
      const action = changed ? fk.onUpdate : fk.onDelete;
      if (!['c', 'n', 'd'].includes(action)) continue;
      if (changed && !fk.refColumns.some((c) => changed.includes(c))) continue;
      if (fk.refColumns.some((c) => (row[c] ?? null) === null)) continue;
      const params: (string | null)[] = [];
      const where = fk.columns
        .map((name, i) => `_c.${quoteIdent(name)} = ${bind(params, row[fk.refColumns[i]!]!)}::${column(child, name).castType}`)
        .join(' AND ');
      const found = await tx.query(`SELECT 1 FROM ${qualified(child)} AS _c WHERE ${where} LIMIT 1`, params);
      if (found.rows.length) throw new ReferencedError(child.name);
    }
  }
}

export async function insertRow(db: PGlite, table: Table, values: Row): Promise<Change> {
  const columns = table.columns.filter((c) => !c.generated && Object.hasOwn(values, c.name));
  const params: (string | null)[] = [];
  const placeholders = columns.map((c) => `${bind(params, values[c.name]!)}::${c.castType}`);
  const overriding = columns.some((c) => c.identity === 'a') ? 'OVERRIDING SYSTEM VALUE ' : '';
  const body = columns.length
    ? `(${columns.map((c) => quoteIdent(c.name)).join(', ')}) ${overriding}VALUES (${placeholders.join(', ')})`
    : 'DEFAULT VALUES';
  const result = await db.query<Row>(
    `INSERT INTO ${qualified(table)} AS _x ${body} RETURNING ${selectList(table, '_x')}`,
    params,
  );
  return { kind: 'insert', table, row: one(result.rows) };
}

export async function updateRow(db: PGlite, schema: Table[], table: Table, row: Row, values: Row): Promise<Change> {
  const columns = table.columns.filter((c) => !c.generated && c.identity !== 'a' && Object.hasOwn(values, c.name));
  if (!columns.length) throw new Error('Nothing to update');
  return db.transaction(async (tx) => {
    await assertNoSideEffects(
      tx,
      schema,
      table,
      row,
      columns.filter((c) => values[c.name] !== row[c.name]).map((c) => c.name),
    );
    const params: (string | null)[] = [];
    const set = columns.map((c) => `${quoteIdent(c.name)} = ${bind(params, values[c.name]!)}::${c.castType}`);
    const where = target(table, row, params);
    const result = await tx.query<Row>(
      `UPDATE ${qualified(table)} AS _x SET ${set.join(', ')} WHERE ${where} RETURNING ${selectList(table, '_x')}`,
      params,
    );
    return { kind: 'update' as const, table, before: row, after: one(result.rows) };
  });
}

export async function deleteRow(db: PGlite, schema: Table[], table: Table, row: Row): Promise<Change> {
  return db.transaction(async (tx) => {
    await assertNoSideEffects(tx, schema, table, row, null);
    const params: (string | null)[] = [];
    const where = target(table, row, params);
    const result = await tx.query<Row>(
      `DELETE FROM ${qualified(table)} AS _x WHERE ${where} RETURNING ${selectList(table, '_x')}`,
      params,
    );
    return { kind: 'delete' as const, table, row: one(result.rows) };
  });
}

export async function undoChange(db: PGlite, schema: Table[], change: Change): Promise<void> {
  const { table } = change;
  if (change.kind === 'insert') {
    await deleteRow(db, schema, table, change.row);
  } else if (change.kind === 'delete') {
    await insertRow(db, table, change.row);
  } else {
    const values: Row = {};
    for (const c of table.columns) {
      if (change.before[c.name] !== change.after[c.name]) values[c.name] = change.before[c.name]!;
    }
    if (Object.keys(values).length) await updateRow(db, schema, table, change.after, values);
  }
}

export async function allRows(db: PGlite, table: Table): Promise<Row[]> {
  const order = [...table.primaryKey.map((c) => `_t.${quoteIdent(c)}`), '_t.tableoid', '_t.ctid'].join(', ');
  const result = await db.query<Row>(`SELECT ${selectList(table, '_t')} FROM ${qualified(table)} AS _t ORDER BY ${order}`);
  return result.rows;
}
