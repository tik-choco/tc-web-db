import type { PGlite } from '@electric-sql/pglite';

export interface Column {
  name: string;
  /** Type as declared, e.g. `character varying(40)`. */
  type: string;
  /** Type without length or precision, safe to cast text input to. */
  castType: string;
  notNull: boolean;
  generated: boolean;
  /** `a`: GENERATED ALWAYS AS IDENTITY, `d`: BY DEFAULT. */
  identity: '' | 'a' | 'd';
}

export interface ForeignKey {
  name: string;
  columns: string[];
  refSchema: string;
  refTable: string;
  refColumns: string[];
  /** pg_constraint codes: a, r, c (cascade), n (set null), d (set default). */
  onDelete: string;
  onUpdate: string;
}

export interface Table {
  schema: string;
  name: string;
  columns: Column[];
  primaryKey: string[];
  foreignKeys: ForeignKey[];
}

export const tableKey = (schema: string, name: string): string => JSON.stringify([schema, name]);

const USER_SCHEMA = `n.nspname <> 'information_schema' AND n.nspname !~ '^pg_'`;

const columnNames = (key: string, relation: string): string => `
  (SELECT json_agg(a.attname ORDER BY k.ord)
     FROM unnest(con.${key}) WITH ORDINALITY AS k(num, ord)
     JOIN pg_attribute a ON a.attrelid = con.${relation} AND a.attnum = k.num)`;

export async function readSchema(db: PGlite): Promise<Table[]> {
  const columns = await db.query<{
    schema: string;
    table: string;
    col: string | null;
    type: string;
    cast_type: string;
    not_null: boolean;
    generated: string;
    identity: Column['identity'];
  }>(`
    SELECT n.nspname AS "schema", c.relname AS "table", a.attname AS col,
           format_type(a.atttypid, a.atttypmod) AS type,
           format_type(a.atttypid, -1) AS cast_type,
           a.attnotnull AS not_null, a.attgenerated AS generated, a.attidentity AS identity
      FROM pg_class c
      JOIN pg_namespace n ON n.oid = c.relnamespace
      LEFT JOIN pg_attribute a ON a.attrelid = c.oid AND a.attnum > 0 AND NOT a.attisdropped
     WHERE c.relkind IN ('r', 'p') AND NOT c.relispartition AND ${USER_SCHEMA}
     ORDER BY n.nspname, c.relname, a.attnum`);

  const tables = new Map<string, Table>();
  for (const r of columns.rows) {
    const key = tableKey(r.schema, r.table);
    let table = tables.get(key);
    if (!table) {
      table = { schema: r.schema, name: r.table, columns: [], primaryKey: [], foreignKeys: [] };
      tables.set(key, table);
    }
    if (r.col === null) continue;
    table.columns.push({
      name: r.col,
      type: r.type,
      castType: r.cast_type,
      notNull: r.not_null,
      generated: r.generated !== '' && r.generated !== '\0',
      identity: r.identity === 'a' || r.identity === 'd' ? r.identity : '',
    });
  }

  const constraints = await db.query<{
    kind: 'p' | 'f';
    schema: string;
    table: string;
    name: string;
    cols: string[];
    ref_schema: string | null;
    ref_table: string | null;
    ref_cols: string[] | null;
    on_delete: string;
    on_update: string;
  }>(`
    SELECT con.contype AS kind, n.nspname AS "schema", c.relname AS "table", con.conname AS name,
           ${columnNames('conkey', 'conrelid')} AS cols,
           fn.nspname AS ref_schema, fc.relname AS ref_table,
           ${columnNames('confkey', 'confrelid')} AS ref_cols,
           con.confdeltype AS on_delete, con.confupdtype AS on_update
      FROM pg_constraint con
      JOIN pg_class c ON c.oid = con.conrelid
      JOIN pg_namespace n ON n.oid = c.relnamespace
      LEFT JOIN pg_class fc ON fc.oid = con.confrelid
      LEFT JOIN pg_namespace fn ON fn.oid = fc.relnamespace
     WHERE con.contype IN ('p', 'f') AND con.conparentid = 0 AND ${USER_SCHEMA}
     ORDER BY con.conname`);

  for (const r of constraints.rows) {
    const table = tables.get(tableKey(r.schema, r.table));
    if (!table) continue;
    if (r.kind === 'p') table.primaryKey = r.cols;
    else {
      table.foreignKeys.push({
        name: r.name,
        columns: r.cols,
        refSchema: r.ref_schema!,
        refTable: r.ref_table!,
        refColumns: r.ref_cols!,
        onDelete: r.on_delete,
        onUpdate: r.on_update,
      });
    }
  }
  return [...tables.values()];
}
