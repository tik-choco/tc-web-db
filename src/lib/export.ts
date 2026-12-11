import type { PGlite } from '@electric-sql/pglite';
import { pgDump } from '@electric-sql/pglite-tools/pg_dump';
import { toCsvFile } from './csv';
import { allRows } from './rows';
import type { Table } from './schema';

/** Plain-format dump produced by PostgreSQL's own pg_dump (wasm build). */
export async function exportSql(db: PGlite): Promise<string> {
  try {
    const file = await pgDump({ pg: db });
    return await file.text();
  } finally {
    await db.exec('DEALLOCATE ALL; RESET ALL; SET search_path TO public');
  }
}

export async function exportCsv(db: PGlite, table: Table): Promise<string> {
  const rows = await allRows(db, table);
  const names = table.columns.map((c) => c.name);
  return toCsvFile([names, ...rows.map((r) => names.map((n) => r[n] ?? null))]);
}
