import type { PGlite, Transaction } from '@electric-sql/pglite';
import { parseCsv, toCsv, type CsvValue } from './csv';
import { quoteIdent } from './ident';
import { splitSql, type Statement } from './sql-split';

export interface ImportReport {
  executed: number;
  skipped: number;
  errors: { sql: string; message: string }[];
}

/** Server-side ownership and privileges have no meaning in a browser database. */
const IGNORED = [
  /^(GRANT|REVOKE)\s/i,
  /^ALTER\s+DEFAULT\s+PRIVILEGES\s/i,
  /^ALTER\s[^']*\sOWNER\s+TO\s+("[^"]+"|[\w$]+)$/i,
  /^CREATE\s+SCHEMA\s+public$/i,
];

const BATCH = 500;

const message = (e: unknown): string => (e instanceof Error ? e.message : String(e));

export async function importSql(db: PGlite, text: string): Promise<ImportReport> {
  const report: ImportReport = { executed: 0, skipped: 0, errors: [] };

  const run = async ({ sql, copyData }: Statement): Promise<void> => {
    try {
      if (copyData === undefined) await db.exec(sql);
      else {
        const copy = sql.replace(/\bFROM\s+stdin\b(?=[^"]*$)/i, "FROM '/dev/blob'");
        await db.query(copy, [], { blob: new Blob([copyData]) });
      }
      report.executed++;
    } catch (e) {
      // Settings of a newer server may be unknown here.
      if (/^SET\s/i.test(sql)) report.skipped++;
      else report.errors.push({ sql: sql.slice(0, 120), message: message(e) });
    }
  };

  // Every call is flushed to storage, so INSERTs are sent in groups.
  let inserts: Statement[] = [];
  const flush = async (): Promise<void> => {
    const group = inserts;
    inserts = [];
    if (!group.length) return;
    try {
      await db.exec(group.map((s) => s.sql).join(';\n'));
      report.executed += group.length;
    } catch {
      for (const s of group) await run(s);
    }
  };

  try {
    for (const statement of splitSql(text)) {
      if (IGNORED.some((re) => re.test(statement.sql))) {
        report.skipped++;
      } else if (/^INSERT\s/i.test(statement.sql)) {
        inserts.push(statement);
        if (inserts.length >= BATCH) await flush();
      } else {
        await flush();
        await run(statement);
      }
    }
    await flush();
  } finally {
    // pg_dump empties search_path; a script may also leave a transaction open.
    await db.exec('ROLLBACK');
    // RESET ALL uses pg_catalog instead of PGlite's initial public search path.
    await db.exec('RESET ALL; SET search_path TO public');
  }
  return report;
}

export async function copyRows(tx: Transaction, table: string, columns: string[], rows: CsvValue[][]): Promise<void> {
  if (!rows.length) return;
  await tx.query(`COPY ${table} (${columns.map(quoteIdent).join(', ')}) FROM '/dev/blob' WITH (FORMAT csv)`, [], {
    blob: new Blob([toCsv(rows)]),
  });
}

function inferType(values: CsvValue[]): string {
  const present = values.filter((v): v is string => v !== null);
  if (!present.length) return 'text';
  // Leading zeros (codes, phone numbers) must stay text.
  if (present.every((v) => /^-?(0|[1-9]\d{0,17})$/.test(v))) return 'bigint';
  if (present.every((v) => /^-?(0|[1-9]\d*)(\.\d+)?$/.test(v))) return 'numeric';
  return 'text';
}

function uniqueNames(names: string[]): string[] {
  const used = new Set<string>();
  return names.map((name, i) => {
    const base = name.trim() || `column${i + 1}`;
    let candidate = base;
    for (let n = 2; used.has(candidate); n++) candidate = `${base}_${n}`;
    used.add(candidate);
    return candidate;
  });
}

/** Creates a new table named after the file. Returns the table name. */
export async function importCsv(db: PGlite, fileName: string, text: string): Promise<string> {
  const [header, ...rows] = parseCsv(text);
  if (!header) throw new Error('CSV: the file is empty');
  const bad = rows.findIndex((r) => r.length !== header.length);
  if (bad >= 0) throw new Error(`CSV: record ${bad + 2} has ${rows[bad]!.length} fields, expected ${header.length}`);

  const columns = uniqueNames(header.map((h) => h ?? ''));
  const base = fileName.replace(/\.[^.]*$/, '').trim() || 'table';
  let name = base;
  for (let n = 2; ; n++) {
    const found = await db.query<{ used: boolean }>('SELECT to_regclass($1::text) IS NOT NULL AS used', [
      `public.${quoteIdent(name)}`,
    ]);
    if (!found.rows[0]!.used) break;
    name = `${base}_${n}`;
  }

  const table = `public.${quoteIdent(name)}`;
  const definitions = columns.map((c, i) => `${quoteIdent(c)} ${inferType(rows.map((r) => r[i]!))}`);
  await db.transaction(async (tx) => {
    await tx.exec(`CREATE TABLE ${table} (${definitions.join(', ')})`);
    await copyRows(tx, table, columns, rows);
  });
  return name;
}

export async function clearDatabase(db: PGlite): Promise<void> {
  const schemas = await db.query<{ name: string }>(
    `SELECT nspname AS name FROM pg_namespace WHERE nspname <> 'information_schema' AND nspname !~ '^pg_'`,
  );
  await db.transaction(async (tx) => {
    for (const { name } of schemas.rows) await tx.exec(`DROP SCHEMA ${quoteIdent(name)} CASCADE`);
    await tx.exec('CREATE SCHEMA public');
  });
}
