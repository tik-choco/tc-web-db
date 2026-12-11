// All names and values here are fictional.
import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { parseCsv, toCsv } from '../src/lib/csv';
import { Calc } from '../src/lib/sheet/calc';
import { computedRows, fillSheet, rowsToInputs } from '../src/lib/sheet/convert';
import { addSheet, getFormat, newWorkbook, setFormat, setRaw, type Workbook } from '../src/lib/sheet/model';
import { readXlsx, writeXlsx } from '../src/lib/sheet/xlsx';

/**
 * A: judgement, B: value, C: date as text (as CSV loads it), D: code, E: blank
 * or empty text. Formulas are evaluated in H1.
 */
const DATA = [
  ['超過', '10', '2026-11-30', 'AB-1', ''],
  ['適合', '20', '2026-12-01', 'ab-22', "'"],
  ['超過', '30', '2026-12-02', 'A*3', 'x'],
  ['適合', "'40", '2026-12-11', 'XY?', ''],
];

function book(rows: string[][] = DATA): Workbook {
  const wb = newWorkbook();
  rows.forEach((line, r) => line.forEach((raw, c) => setRaw(wb.sheets[0]!, r, c, raw)));
  return wb;
}

function run(formula: string, wb = book()): string {
  setRaw(wb.sheets[0]!, 0, 7, formula);
  return new Calc(wb).display(0, 0, 7);
}

/** Checks `formula -> shown value` pairs against the data above. */
const check = (cases: Record<string, string>): void => {
  for (const [formula, expected] of Object.entries(cases)) expect([formula, run(formula)]).toEqual([formula, expected]);
};

describe('conditional aggregates', () => {
  it('COUNTIF', () => {
    check({
      '=COUNTIF(A1:A4,"超過")': '2',
      '=COUNTIF(B1:B4,">10")': '3',
      '=COUNTIF(B1:B4,40)': '1',
      '=COUNTIF(B1:B4,"40")': '1',
      '=COUNTIF(C1:C4,"<=2026/12/1")': '2',
      '=COUNTIF(D1:D4,"ab-*")': '2',
      '=COUNTIF(D1:D4,"AB-?")': '1',
      '=COUNTIF(D1:D4,"A~*3")': '1',
      '=COUNTIF(D1:D4,"XY~?")': '1',
      '=COUNTIF(A1:A4,"<>超過")': '2',
      '=COUNTIF(E1:E4,"<>")': '2',
      '=COUNTIF(E1:E4,"")': '3',
      '=COUNTIF(E1:E4,"=")': '2',
      '=COUNTIF(E1:E200,"")': '199',
      '=COUNTIF(5,1)': '#VALUE!',
      '=COUNTIF(A1:A4)': '#VALUE!',
      '=COUNTIF(Nowhere!A1:A4,1)': '#REF!',
    });
  });

  it('reads another sheet', () => {
    const wb = book();
    const other = addSheet(wb, '水質調査');
    ['超過', '適合', '超過'].forEach((v, r) => setRaw(other, r + 1, 8, v));
    expect(run('=COUNTIF(水質調査!I2:I5,"超過")', wb)).toBe('2');
  });

  it('COUNTIFS and COUNTBLANK', () => {
    check({
      '=COUNTIFS(A1:A4,"超過",B1:B4,">10")': '1',
      '=COUNTIFS(A1:A4,"超過",B1:B3,">10")': '#VALUE!',
      '=COUNTIFS(A1:A4,"超過",B1:B4)': '#VALUE!',
      '=COUNTBLANK(E1:E4)': '3',
      '=COUNTBLANK(E1:E500)': '499',
      '=COUNTBLANK(1)': '#VALUE!',
    });
  });

  it('SUMIF and SUMIFS', () => {
    check({
      '=SUMIF(A1:A4,"超過",B1:B4)': '40',
      '=SUMIF(A1:A4,"超過",B1)': '40',
      '=SUMIF(B1:B4,">15")': '50',
      '=SUMIF(A1:A4,"なし",B1:B4)': '0',
      '=SUMIFS(B1:B4,A1:A4,"超過",C1:C4,">2026/12/1")': '30',
      '=SUMIFS(B1:B3,A1:A4,"超過")': '#VALUE!',
      '=SUMIF(A1:A4)': '#VALUE!',
    });
    const wb = book([['x', '=1/0'], ['y', '5']]);
    expect(run('=SUMIF(A1:A2,"y",B1:B2)', wb)).toBe('5');
    expect(run('=SUMIF(A1:A2,"x",B1:B2)', wb)).toBe('#DIV/0!');
  });

  it('AVERAGEIF and AVERAGEIFS', () => {
    check({
      '=AVERAGEIF(A1:A4,"超過",B1:B4)': '20',
      '=AVERAGEIF(B1:B4,"<25")': '15',
      '=AVERAGEIF(A1:A4,"なし",B1:B4)': '#DIV/0!',
      '=AVERAGEIFS(B1:B4,A1:A4,"超過",B1:B4,">10")': '30',
      '=AVERAGEIFS(B1:B4,A1:A4,"なし")': '#DIV/0!',
    });
  });
});

describe('statistics and maths', () => {
  it('MEDIAN, STDEV, VAR, PRODUCT', () => {
    check({
      '=MEDIAN(B1:B4)': '20',
      '=MEDIAN(1,4,2,3)': '2.5',
      '=MEDIAN(A1:A4)': '#NUM!',
      '=STDEV(B1:B3)': '10',
      '=STDEV.S(B1:B3)': '10',
      '=_xlfn.STDEV.S(B1:B3)': '10',
      '=STDEV.P(2,4,4,4,5,5,7,9)': '2',
      '=VAR(B1:B3)': '100',
      '=VAR.S(B1:B3)': '100',
      '=VAR.P(1,3)': '1',
      '=STDEV(1)': '#DIV/0!',
      '=VAR.P(A1:A4)': '#DIV/0!',
      '=PRODUCT(B1:B3,2)': '12000',
      '=PRODUCT(A1:A4)': '0',
      '=PRODUCT("a")': '#VALUE!',
      '=MEDIAN(1/0)': '#DIV/0!',
    });
  });

  it('SUMPRODUCT', () => {
    check({
      '=SUMPRODUCT(B1:B3,B1:B3)': '1400',
      '=SUMPRODUCT(B1:B4)': '60',
      '=SUMPRODUCT(2,3)': '6',
      '=SUMPRODUCT(B1:B3,B1:B2)': '#VALUE!',
      '=SUMPRODUCT(B1:B2,1/0)': '#DIV/0!',
    });
  });

  it('rounding, MOD, SQRT, POWER', () => {
    check({
      '=ROUNDUP(3.141,2)': '3.15',
      '=ROUNDUP(-3.141,2)': '-3.15',
      '=ROUNDUP(1.1,1)': '1.1',
      '=ROUNDDOWN(-3.149,2)': '-3.14',
      '=ROUNDDOWN(1234,-2)': '1200',
      '=ROUNDUP("a",1)': '#VALUE!',
      '=INT(-1.5)': '-2',
      '=INT("x")': '#VALUE!',
      '=MOD(7,3)': '1',
      '=MOD(-7,3)': '2',
      '=MOD(7,-3)': '-2',
      '=MOD(1,0)': '#DIV/0!',
      '=SQRT(16)': '4',
      '=SQRT(-1)': '#NUM!',
      '=POWER(2,10)': '1024',
      '=POWER(0,-1)': '#DIV/0!',
      '=POWER(-8,0.5)': '#NUM!',
    });
  });
});

describe('lookup', () => {
  it('VLOOKUP and HLOOKUP', () => {
    check({
      '=VLOOKUP("ab-22",D1:E3,1,FALSE)': 'ab-22',
      '=VLOOKUP(30,B1:C3,2,FALSE)': '2026-12-02',
      '=VLOOKUP(25,B1:C3,2)': '2026-12-01',
      '=VLOOKUP(99,B1:C3,2,TRUE)': '2026-12-02',
      '=VLOOKUP(5,B1:C3,2)': '#N/A',
      '=VLOOKUP(25,B1:C3,2,0)': '#N/A',
      '=VLOOKUP(10,B1:C3,3,0)': '#REF!',
      '=VLOOKUP(10,B1:C3,0,0)': '#VALUE!',
      '=VLOOKUP("10",B1:C3,2,0)': '#N/A',
      '=HLOOKUP("超過",A1:D2,2,FALSE)': '適合',
      '=HLOOKUP("none",A1:D2,2,FALSE)': '#N/A',
    });
  });

  it('INDEX and MATCH', () => {
    check({
      '=INDEX(B1:B3,2)': '20',
      '=INDEX(A1:D1,2)': '10',
      '=INDEX(A1:D4,3,2)': '30',
      '=SUM(INDEX(A1:B3,0,2))': '60',
      '=INDEX(B1:B3,4)': '#REF!',
      '=INDEX(B1:B3,-1)': '#VALUE!',
      '=MATCH("適合",A1:A4,0)': '2',
      '=MATCH("a?-22",D1:D4,0)': '2',
      '=MATCH(25,B1:B3)': '2',
      '=MATCH(25,B1:B3,1)': '2',
      '=MATCH(5,B1:B3,1)': '#N/A',
      '=MATCH(15,F1:F3,-1)': '#N/A',
      '=MATCH(1,A1:B4,0)': '#N/A',
      '=INDEX(C1:C4,MATCH(30,B1:B4,0))': '2026-12-02',
    });
    const wb = book([['30'], ['20'], ['10']]);
    expect(run('=MATCH(15,A1:A3,-1)', wb)).toBe('2');
  });

  it('XLOOKUP', () => {
    check({
      '=XLOOKUP(20,B1:B3,C1:C3)': '2026-12-01',
      '=XLOOKUP("a*3",D1:D3,B1:B3)': '30',
      '=XLOOKUP(99,B1:B3,C1:C3)': '#N/A',
      '=XLOOKUP(99,B1:B3,C1:C3,"なし")': 'なし',
      '=XLOOKUP(99,B1:B3,C1:C3,)': '#N/A',
      '=SUM(XLOOKUP("適合",A1:A3,B1:C3))': '20',
      '=XLOOKUP(1,B1:B3,C1:C2)': '#VALUE!',
    });
  });
});

describe('text', () => {
  it('cuts, joins and converts', () => {
    check({
      '=LEFT("abc",2)': 'ab',
      '=LEFT("abc")': 'a',
      '=LEFT("a",-1)': '#VALUE!',
      '=RIGHT("abc",2)': 'bc',
      '=RIGHT("abc",0)': '',
      '=RIGHT("abc",-1)': '#VALUE!',
      '=MID("abcdef",2,3)': 'bcd',
      '=MID("abc",0,1)': '#VALUE!',
      '=TRIM("  a   b ")': 'a b',
      '=UPPER("aB")': 'AB',
      '=LOWER("aB")': 'ab',
      '=SUBSTITUTE("a-b-c","-","+")': 'a+b+c',
      '=SUBSTITUTE("a-b-c","-","+",2)': 'a-b+c',
      '=SUBSTITUTE("a","a","b",0)': '#VALUE!',
      '=FIND("b","aBb")': '3',
      '=SEARCH("b","aBb")': '2',
      '=SEARCH("c?e","abcde")': '3',
      '=FIND("z","abc")': '#VALUE!',
      '=SEARCH("a","abc",9)': '#VALUE!',
      '=VALUE("1,200")+1': '1201',
      '=VALUE("50%")': '0.5',
      '=VALUE("abc")': '#VALUE!',
      '=TEXTJOIN(",",TRUE,E1:E4,"y")': 'x,y',
      '=TEXTJOIN("-",FALSE,"a","","b")': 'a--b',
      '=TEXTJOIN(",",TRUE,1/0)': '#DIV/0!',
      '=REPT("ab",3)': 'ababab',
      '=REPT("a",-1)': '#VALUE!',
    });
  });
});

describe('information and logic', () => {
  it('tests values', () => {
    check({
      '=ISBLANK(E1)': 'TRUE',
      '=ISBLANK(E2)': 'FALSE',
      '=ISNUMBER(B1)': 'TRUE',
      '=ISNUMBER(B4)': 'FALSE',
      '=ISTEXT(B4)': 'TRUE',
      '=ISERROR(1/0)': 'TRUE',
      '=ISERROR(B1)': 'FALSE',
      '=IFS(B1>20,"高",B1>5,"中")': '中',
      '=IFS(FALSE,1)': '#N/A',
      '=IFS(TRUE)': '#VALUE!',
      '=IFS(1/0,1)': '#DIV/0!',
      '=IFNA(MATCH(1,B1:B3,0),"なし")': 'なし',
      '=IFNA(1/0,"x")': '#DIV/0!',
      '=NOSUCH(1)': '#NAME?',
      '=CONSTRUCTOR(1)': '#NAME?',
    });
  });
});

describe('dates', () => {
  it('shifts months and reads parts', () => {
    check({
      '=TEXT(EDATE("2026-01-31",1),"yyyy-mm-dd")': '2026-02-28',
      '=TEXT(EDATE("2026-03-15",-3),"yyyy-mm-dd")': '2025-12-15',
      '=TEXT(EOMONTH("2028-01-15",1),"yyyy-mm-dd")': '2028-02-29',
      '=EDATE("x",1)': '#VALUE!',
      '=EOMONTH(-1,1)': '#NUM!',
      '=WEEKDAY("2026-12-11")': '6',
      '=WEEKDAY("2026-12-11",2)': '5',
      '=WEEKDAY("2026-12-13",2)': '7',
      '=WEEKDAY("2026-12-11",9)': '#NUM!',
      '=HOUR("2026-12-11 09:30:45")': '9',
      '=MINUTE("09:30:45")': '30',
      '=SECOND("09:30:45")': '45',
      '=HOUR("x")': '#VALUE!',
      '=DATEDIF("2024-03-15","2026-03-14","Y")': '1',
      '=DATEDIF("2024-03-15","2026-03-14","M")': '23',
      '=DATEDIF("2026-12-01","2026-12-11","d")': '10',
      '=DATEDIF("2026-12-11","2026-12-01","D")': '#NUM!',
      '=DATEDIF("2026-12-01","2026-12-11","W")': '#NUM!',
    });
  });
});

describe('XLSX', () => {
  it('stores newer functions with their prefix and reads them back', () => {
    const wb = book([['=STDEV.S(1,2,3)', '=IFS(TRUE,"IFS(")', '=COUNTIFS(C1:C2,1)']]);
    const xml = strFromU8(unzipSync(writeXlsx(wb))['xl/worksheets/sheet1.xml']!);
    expect(xml).toContain('<f>_xlfn.STDEV.S(1,2,3)</f>');
    expect(xml).toContain('<f>_xlfn.IFS(TRUE,&quot;IFS(&quot;)</f>');
    expect(xml).toContain('<f>COUNTIFS(C1:C2,1)</f>');
    expect(computedRows(readXlsx(writeXlsx(wb)), 0)).toEqual([['1', 'IFS(', '0']]);
  });
});

describe('trailing zeros', () => {
  const csv = 'a,b,c,d,e,f\r\n7.0,1.50,0.10,-3.00,100,0012\r\n';

  function load(text: string): Workbook {
    const [header = [], ...rows] = parseCsv(text);
    const wb = newWorkbook();
    fillSheet(wb.sheets[0]!, rowsToInputs(header.map((v) => v ?? ''), rows));
    return wb;
  }

  it('returns CSV decimals as they came', () => {
    const wb = load(csv);
    expect(toCsv(computedRows(wb, 0))).toBe(csv);
    expect([0, 1, 2, 3, 4, 5].map((c) => new Calc(wb).shown(0, 1, c))).toEqual([
      '7.0',
      '1.50',
      '0.10',
      '-3.00',
      '100',
      '0012',
    ]);
    expect([0, 4, 5].map((c) => getFormat(wb.sheets[0]!, 1, c))).toEqual(['0.0', '', '']);
    // Exponent notation is a number as before, written in the plain form.
    expect(toCsv(computedRows(load('n\r\n1e3\r\n'), 0))).toBe('n\r\n1000\r\n');
  });

  it('calculates with them as numbers', () => {
    const wb = load('n\r\n7.0\r\n8.0\r\n');
    setRaw(wb.sheets[0]!, 3, 0, '=AVERAGE(A2:A3)');
    expect(new Calc(wb).value(0, 3, 0)).toBe(7.5);
  });

  it('never rounds a value away on export', () => {
    const wb = book([['65.975', '=65.975', '2', '7']]);
    ['0.00', '0.00', '0.00', '#,##0.00'].forEach((code, c) => setFormat(wb.sheets[0]!, 0, c, code));
    expect(computedRows(wb, 0)).toEqual([['65.975', '65.975', '2.00', '7']]);
  });

  it('shows them in Excel through the number format', () => {
    const wb = load('n\r\n7.0\r\n');
    const files = unzipSync(writeXlsx(wb));
    const styles = strFromU8(files['xl/styles.xml']!);
    const id = /<numFmt numFmtId="(\d+)" formatCode="0\.0"\/>/.exec(styles)?.[1];
    expect(id).toBeDefined();
    expect(styles).toContain(`<xf numFmtId="${id}"`);
    expect(strFromU8(files['xl/worksheets/sheet1.xml']!)).toContain('<c r="A2" s="1"><v>7</v></c>');
    expect(new Calc(readXlsx(writeXlsx(wb))).shown(0, 1, 0)).toBe('7.0');
  });
});
