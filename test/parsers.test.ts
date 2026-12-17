import { describe, expect, it } from 'vitest';
import { MESSAGES, detectLanguage, translate } from '../src/i18n';
import { parseCsv, toCsv } from '../src/lib/csv';
import { isReadOnly } from '../src/lib/query';
import { splitSql } from '../src/lib/sql-split';

describe('splitSql', () => {
  it('ignores semicolons inside strings, identifiers, comments and dollar quotes', () => {
    const sql = `-- a; comment
      SELECT ';', "a;b", E'\\';'; /* ; /* nested; */ ; */
      CREATE FUNCTION f() RETURNS int LANGUAGE sql AS $body$ SELECT 1; $body$;`;
    expect(splitSql(sql).map((s) => s.sql)).toEqual([
      `SELECT ';', "a;b", E'\\';'`,
      'CREATE FUNCTION f() RETURNS int LANGUAGE sql AS $body$ SELECT 1; $body$',
    ]);
  });

  it('reads COPY blocks and skips psql commands, also with CRLF', () => {
    const dump = '\\restrict abc\r\nCOPY public.t (a, b) FROM stdin;\r\n1\tx;y\r\n2\t\\N\r\n\\.\r\nSELECT 1;\r\n';
    expect(splitSql(dump)).toEqual([
      { sql: 'COPY public.t (a, b) FROM stdin', copyData: '1\tx;y\r\n2\t\\N\r\n' },
      { sql: 'SELECT 1' },
    ]);
  });

  it('rejects a truncated COPY block', () => {
    expect(() => splitSql('COPY t FROM stdin;\n1\n')).toThrow();
  });
});

describe('CSV', () => {
  it('distinguishes NULL from an empty string and round-trips', () => {
    const rows = [
      ['a', 'b'],
      [null, ''],
      ['x,"y"\nz', '\\.'],
    ];
    expect(parseCsv(toCsv(rows))).toEqual(rows);
  });

  it('handles a BOM, blank lines and a trailing comma', () => {
    expect(parseCsv('﻿a,b\n\n1,')).toEqual([
      ['a', 'b'],
      ['1', null],
    ]);
  });

  it('rejects an unterminated quote', () => {
    expect(() => parseCsv('a\n"x')).toThrow();
  });
});

describe('isReadOnly', () => {
  it('asks for confirmation unless every statement is a read', () => {
    expect(isReadOnly('SELECT 1; EXPLAIN DELETE FROM t')).toBe(true);
    for (const sql of ['DELETE FROM t', 'SELECT 1; DROP TABLE t', 'SELECT * INTO u FROM t', 'EXPLAIN ANALYZE DELETE FROM t']) {
      expect(isReadOnly(sql)).toBe(false);
    }
  });
});

describe('i18n', () => {
  it('names the retry button in the guidance shown while another tab is open', () => {
    for (const messages of Object.values(MESSAGES)) {
      expect(messages.locked).toContain(messages.retry);
      expect(messages.stillLocked).toContain(messages.retry);
    }
  });

  it('uses the same placeholders in every language', () => {
    const placeholders = (text: string) => (text.match(/\{\w+\}/g) ?? []).sort();
    for (const [key, text] of Object.entries(MESSAGES.ja)) {
      for (const lang of ['en', 'zh'] as const) {
        expect(placeholders(MESSAGES[lang][key as keyof typeof MESSAGES.ja])).toEqual(placeholders(text));
      }
    }
    expect(translate('en', 'affected', { n: 2 })).toBe('2 rows affected');
    expect(detectLanguage(null, 'zh-CN')).toBe('zh');
    expect(detectLanguage('ja', 'en-US')).toBe('ja');
  });
});
