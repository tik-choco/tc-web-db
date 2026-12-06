import type { PGlite } from '@electric-sql/pglite';
import { splitSql } from './sql-split';

export interface ResultSet {
  columns: string[];
  rows: (string | null)[][];
  affected: number;
}

/** Keeps these types as PostgreSQL prints them: int8, bytea, json, jsonb, date, timestamp(tz). */
const asText = (value: string): string => value;
const PARSERS = Object.fromEntries([20, 17, 114, 3802, 1082, 1114, 1184].map((oid) => [oid, asText]));

const format = (v: unknown): string | null => {
  if (v === null || v === undefined) return null;
  return typeof v === 'object' ? JSON.stringify(v) : String(v);
};

export async function runSql(db: PGlite, sql: string): Promise<ResultSet[]> {
  try {
    const results = await db.exec(sql, { rowMode: 'array', parsers: PARSERS });
    return results.map((r) => ({
      columns: r.fields.map((f) => f.name),
      rows: (r.rows as unknown as unknown[][]).map((row) => row.map(format)),
      affected: r.affectedRows ?? 0,
    }));
  } finally {
    await db.exec('ROLLBACK');
    await db.exec('RESET ALL; SET search_path TO public');
  }
}

/** Conservative: anything not obviously a read asks for confirmation. */
export function isReadOnly(sql: string): boolean {
  return splitSql(sql).every(({ sql: s }) => {
    if (/^(select|show|table|values)\b/i.test(s)) return !/\binto\b/i.test(s);
    return /^explain\b/i.test(s) && !/\banaly[sz]e\b/i.test(s);
  });
}
