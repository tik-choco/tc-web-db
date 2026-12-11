// All names and values here are fictional.
import { PGlite } from '@electric-sql/pglite';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { parseCsv, toCsv } from '../src/lib/csv';
import { importCsv } from '../src/lib/import';
import { runSql } from '../src/lib/query';
import { Calc, display } from '../src/lib/sheet/calc';
import { asInput, computedRows, rowsToInputs } from '../src/lib/sheet/convert';
import { colIndex, colName, parseFormula, shiftFormula } from '../src/lib/sheet/formula';
import {
  addSheet,
  checkSheetName,
  copyRect,
  deleteLines,
  deleteSheet,
  getRaw,
  insertLines,
  newWorkbook,
  parseTsv,
  pasteBlock,
  renameSheet,
  setRaw,
  toTsv,
  uniqueSheetName,
  usedSize,
  type Workbook,
} from '../src/lib/sheet/model';
import { readXlsx, writeXlsx } from '../src/lib/sheet/xlsx';

/** Builds a one-sheet workbook from rows of raw input. */
function book(rows: string[][]): Workbook {
  const wb = newWorkbook();
  rows.forEach((line, r) => line.forEach((raw, c) => setRaw(wb.sheets[0]!, r, c, raw)));
  return wb;
}

const show = (wb: Workbook, addr: string, sheet = 0): string => {
  const m = /^([A-Z]+)(\d+)$/.exec(addr)!;
  return new Calc(wb).display(sheet, Number(m[2]) - 1, colIndex(m[1]!));
};

const evaluate = (formula: string): string => show(book([[formula]]), 'A1');

describe('formulas', () => {
  it('names columns like Excel', () => {
    expect([0, 25, 26, 51, 52, 701, 702].map(colName)).toEqual(['A', 'Z', 'AA', 'AZ', 'BA', 'ZZ', 'AAA']);
    expect(['A', 'Z', 'AA', 'ZZ', 'AAA'].map(colIndex)).toEqual([0, 25, 26, 701, 702]);
  });

  it('follows operator precedence', () => {
    expect(evaluate('=1+2*3')).toBe('7');
    expect(evaluate('=(1+2)*3')).toBe('9');
    expect(evaluate('=10/4-1')).toBe('1.5');
    expect(evaluate('=2^3^2')).toBe('64');
    expect(evaluate('=-2^2')).toBe('4');
    expect(evaluate('=50%*4')).toBe('2');
    expect(evaluate('=0.1+0.2')).toBe('0.3');
    expect(evaluate('="a"&1+1')).toBe('a2');
    expect(evaluate('=1+1=2')).toBe('TRUE');
    expect(evaluate('="abc"<"ABD"')).toBe('TRUE');
  });

  it('reports errors', () => {
    expect(evaluate('=1/0')).toBe('#DIV/0!');
    expect(evaluate('="x"+1')).toBe('#VALUE!');
    expect(evaluate('=NOPE(1)')).toBe('#NAME?');
    expect(evaluate('=1+')).toBe('#ERROR!');
    expect(evaluate('=Missing!A1')).toBe('#REF!');
    expect(evaluate('=IFERROR(1/0,"none")')).toBe('none');
  });

  it('evaluates references and functions', () => {
    const wb = book([
      ['10', '20', '=A1+B1', '=SUM(A1:B3)', '=AVERAGE(A1:B3)'],
      ['5', 'text', '=A2*$A$1', '=COUNT(A1:B3)', '=COUNTA(A1:B3)'],
      ['', "'7", '=MIN(A1:B3)&"/"&MAX(A1:B3)', '=ROUND(2.345,2)', '=IF(A1>A2,"big","small")'],
      ['=SUM(A1,B1,"3")', '=AND(TRUE,A1>1)', '=NOT(OR(FALSE,0))', '=CONCAT(A1,"-",B2)', '=LEN("あいう")'],
      ['=ABS(-3)', '=ROUND(-1.5,0)', '=AVERAGE(B2)', '=C1*2', '=A6+1'],
    ]);
    expect(show(wb, 'C1')).toBe('30');
    expect(show(wb, 'D1')).toBe('35');
    expect(show(wb, 'E1')).toBe('11.6666666666667');
    expect(show(wb, 'C2')).toBe('50');
    expect(show(wb, 'D2')).toBe('3');
    expect(show(wb, 'E2')).toBe('5');
    expect(show(wb, 'C3')).toBe('5/20');
    expect(show(wb, 'D3')).toBe('2.35');
    expect(show(wb, 'E3')).toBe('big');
    expect(show(wb, 'A4')).toBe('33');
    expect(show(wb, 'B4')).toBe('TRUE');
    expect(show(wb, 'C4')).toBe('TRUE');
    expect(show(wb, 'D4')).toBe('10-text');
    expect(show(wb, 'E4')).toBe('3');
    expect(show(wb, 'A5')).toBe('3');
    expect(show(wb, 'B5')).toBe('-2');
    expect(show(wb, 'C5')).toBe('#DIV/0!');
    expect(show(wb, 'D5')).toBe('60');
    expect(show(wb, 'E5')).toBe('1');
  });

  it('reads sheet-qualified references', () => {
    const wb = book([['=Data!A1*2', "='My Data'!B2+SUM('My Data'!A1:B2)"]]);
    const data = addSheet(wb, 'Data');
    setRaw(data, 0, 0, '21');
    const mine = addSheet(wb, 'My Data');
    setRaw(mine, 0, 0, '1');
    setRaw(mine, 1, 1, '2');
    expect(show(wb, 'A1')).toBe('42');
    expect(show(wb, 'B1')).toBe('5');
  });

  it('detects circular references', () => {
    const wb = book([['=B1', '=A1', '=A1+1']]);
    expect(show(wb, 'A1')).toBe('#CIRC!');
    expect(show(wb, 'C1')).toBe('#CIRC!');
    expect(evaluate('=A1')).toBe('#CIRC!');
  });

  it('evaluates long dependency chains', () => {
    const wb = book([['1']]);
    for (let r = 1; r < 20_000; r++) setRaw(wb.sheets[0]!, r, 0, `=A${r}+1`);
    expect(show(wb, 'A20000')).toBe('20000');
  });

  it('treats typed text literally', () => {
    const wb = book([["'=1+1", '  12 ', 'true', "'0012"]]);
    expect(show(wb, 'A1')).toBe('=1+1');
    expect(show(wb, 'B1')).toBe('12');
    expect(show(wb, 'C1')).toBe('TRUE');
    expect(show(wb, 'D1')).toBe('0012');
    expect(() => parseFormula('SUM(A1:B2')).toThrow();
  });

  it('shifts relative references when copied', () => {
    expect(shiftFormula('A1+$B$2+C$3+$D4+Other!E5', 1, 2)).toBe('C2+$B$2+E$3+$D5+Other!G6');
    expect(shiftFormula('SUM(A1:B2)', -1, 0)).toBe('SUM(#REF!)');
    expect(shiftFormula('"A1"&A1', 1, 0)).toBe('"A1"&A2');
  });
});

describe('workbook editing', () => {
  it('moves cells and rewrites references when rows and columns change', () => {
    const wb = book([
      ['1', '=A2', '=SUM(A1:A3)'],
      ['2', '', ''],
      ['3', '', ''],
    ]);
    const other = addSheet(wb, 'Other');
    setRaw(other, 0, 0, '=Sheet1!A3*10');
    const sheet = wb.sheets[0]!;

    insertLines(wb, sheet, 'row', 1, 2);
    expect(getRaw(sheet, 3, 0)).toBe('2');
    expect(getRaw(sheet, 0, 1)).toBe('=A4');
    expect(getRaw(sheet, 0, 2)).toBe('=SUM(A1:A5)');
    expect(getRaw(other, 0, 0)).toBe('=Sheet1!A5*10');
    expect(sheet.rows).toBe(102);

    deleteLines(wb, sheet, 'row', 3, 1);
    expect(getRaw(sheet, 0, 1)).toBe('=#REF!');
    expect(getRaw(sheet, 0, 2)).toBe('=SUM(A1:A4)');
    expect(show(wb, 'C1')).toBe('4');

    insertLines(wb, sheet, 'col', 0, 1);
    expect(getRaw(sheet, 0, 3)).toBe('=SUM(B1:B4)');
    expect(getRaw(other, 0, 0)).toBe('=Sheet1!B4*10');
    deleteLines(wb, sheet, 'col', 1, 1);
    expect(getRaw(sheet, 0, 2)).toBe('=SUM(#REF!)');
    expect(getRaw(other, 0, 0)).toBe('=#REF!*10');
  });

  it('renames and deletes sheets', () => {
    const wb = book([['=Data!A1']]);
    addSheet(wb, 'Data');
    expect(checkSheetName(wb, 'data', 0)).toBe('duplicate');
    expect(checkSheetName(wb, 'a/b', 0)).toBe('invalid');
    expect(checkSheetName(wb, ' ', 0)).toBe('empty');
    expect(uniqueSheetName(wb, 'Data')).toBe('Data 2');
    renameSheet(wb, 1, 'My Data');
    expect(getRaw(wb.sheets[0]!, 0, 0)).toBe("='My Data'!A1");
    deleteSheet(wb, 1);
    expect(wb.sheets).toHaveLength(1);
    expect(wb.active).toBe(0);
    expect(show(wb, 'A1')).toBe('#REF!');
  });

  it('copies and pastes blocks', () => {
    const wb = book([
      ['1', '=A1*2'],
      ['2', '=A2*2'],
    ]);
    const sheet = wb.sheets[0]!;
    const clip = copyRect(sheet, { top: 0, left: 0, bottom: 1, right: 1 });
    pasteBlock(sheet, { top: 4, left: 2, bottom: 4, right: 2 }, clip.cells, clip.origin);
    expect(getRaw(sheet, 4, 3)).toBe('=C5*2');
    // A one-cell block fills the whole selection.
    pasteBlock(sheet, { top: 0, left: 5, bottom: 2, right: 5 }, [['=A1+1']], { row: 0, col: 2 });
    expect([0, 1, 2].map((r) => getRaw(sheet, r, 5))).toEqual(['=D1+1', '=D2+1', '=D3+1']);
    pasteBlock(sheet, { top: 200, left: 30, bottom: 200, right: 30 }, [['x', 'y']]);
    expect(sheet.rows).toBe(201);
    expect(sheet.cols).toBe(32);
    expect(usedSize(sheet)).toEqual({ rows: 201, cols: 32 });
  });

  it('reads and writes clipboard text', () => {
    expect(parseTsv('a\tb\r\n1\t2\r\n')).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ]);
    expect(parseTsv('"x\ny"\t"say ""hi"""\n\tz')).toEqual([
      ['x\ny', 'say "hi"'],
      ['', 'z'],
    ]);
    expect(parseTsv('"5" inch\t1')).toEqual([['"5" inch', '1']]);
    const rows = [['a\tb', 'c"d'], ['', 'e\nf']];
    expect(parseTsv(toTsv(rows))).toEqual(rows);
  });
});

describe('conversion', () => {
  it('keeps values as they are when loaded into cells', () => {
    expect(['=1', "'x", '007', '12', 'true', 'TRUE', 'abc', null].map(asInput)).toEqual([
      "'=1",
      "''x",
      "'007",
      '12',
      "'true",
      'TRUE',
      'abc',
      '',
    ]);
    const wb = newWorkbook();
    rowsToInputs(['code', 'n'], [['007', '3'], ['=2', null]]).forEach((line, r) =>
      line.forEach((raw, c) => setRaw(wb.sheets[0]!, r, c, raw)),
    );
    expect(computedRows(wb, 0)).toEqual([
      ['code', 'n'],
      ['007', '3'],
      ['=2', null],
    ]);
  });

  it('exports computed values', () => {
    const wb = book([['a', 'b'], ['1', '=A2/0'], ['=A2+1', '']]);
    expect(toCsv(computedRows(wb, 0, undefined, true))).toBe('a,b\r\n1,#DIV/0!\r\n2,\r\n');
    expect(computedRows(wb, 0, { top: 1, left: 0, bottom: 1, right: 1 })).toEqual([['1', null]]);
  });

  it('round-trips XLSX', () => {
    const wb = book([
      ['name', 'qty', 'price', 'total'],
      ['Sample <A> & "B"', '2', '1.5', '=B2*C2'],
      ["'0012", 'TRUE', '', '=SUM(D2:D2)&" total"'],
      ['', '', '', '=1/0'],
    ]);
    const second = addSheet(wb, 'Second sheet');
    setRaw(second, 0, 0, "='Sheet1'!D2*2");
    wb.active = 0;
    const back = readXlsx(writeXlsx(wb));
    expect(back.sheets.map((s) => s.name)).toEqual(['Sheet1', 'Second sheet']);
    expect(back.sheets[0]!.cells).toEqual(wb.sheets[0]!.cells);
    expect(getRaw(back.sheets[1]!, 0, 0)).toBe("='Sheet1'!D2*2");
    expect(display(new Calc(back).value(1, 0, 0))).toBe('6');
  });

  it('reads shared formulas and shared strings', () => {
    const wb = book([['1', '=A1*2'], ['2', '=A2*2']]);
    const bytes = writeXlsx(wb);
    expect(bytes.length).toBeGreaterThan(0);
    // Hand-written parts as Excel saves them.
    const rels = `<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>`;
    const xlsx = zipSync({
      'xl/workbook.xml': strToU8(`<workbook><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      'xl/_rels/workbook.xml.rels': strToU8(rels),
      'xl/sharedStrings.xml': strToU8(
        `<sst><si><t>plain</t></si><si><r><t>ri</t></r><r><t xml:space="preserve">ch</t></r><rPh><t>ふり</t></rPh></si></sst>`,
      ),
      'xl/worksheets/sheet1.xml': strToU8(
        `<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>` +
          `<row r="2"><c r="A2"><v>3</v></c><c r="B2"><f t="shared" ref="B2:B3" si="0">A2*2</f><v>6</v></c></row>` +
          `<row r="3"><c r="A3"><v>4</v></c><c r="B3"><f t="shared" si="0"/><v>8</v></c><c r="C3" t="e"><v>#N/A</v></c></row>` +
          `</sheetData></worksheet>`,
      ),
    });
    const read = readXlsx(xlsx);
    expect(read.sheets[0]!.cells).toEqual({
      '0,0': 'plain',
      '0,1': 'rich',
      '1,0': '3',
      '1,1': '=A2*2',
      '2,0': '4',
      '2,1': '=A3*2',
      '2,2': '=#N/A',
    });
  });

  it('creates a database table from a sheet', async () => {
    const wb = book([['item', 'qty', 'double'], ['pen', '2', '=B2*2'], ['ink', '', '=B3*2']]);
    const db = new PGlite();
    try {
      const name = await importCsv(db, 'Sheet1.csv', toCsv(computedRows(wb, 0)));
      expect(name).toBe('Sheet1');
      const [result] = await runSql(db, 'SELECT * FROM "Sheet1" ORDER BY item');
      expect(result!.rows).toEqual([
        ['ink', null, '0'],
        ['pen', '2', '4'],
      ]);
      expect(parseCsv(toCsv(computedRows(wb, 0)))[0]).toEqual(['item', 'qty', 'double']);
    } finally {
      await db.close();
    }
  });
});
