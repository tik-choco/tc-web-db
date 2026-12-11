// All names and values here are fictional.
import { PGlite } from '@electric-sql/pglite';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { BOM, parseCsv, toCsv, toCsvFile } from '../src/lib/csv';
import { exportCsv } from '../src/lib/export';
import { importCsv } from '../src/lib/import';
import { allRows } from '../src/lib/rows';
import { readSchema } from '../src/lib/schema';
import { parseBackup, writeBackup } from '../src/lib/sheet/backup';
import { Calc } from '../src/lib/sheet/calc';
import { asInput, computedRows, rowsToInputs } from '../src/lib/sheet/convert';
import { parseDateInput, partsFromSerial, serialFromYmd } from '../src/lib/sheet/date';
import {
  addSheet,
  cleanWorkbook,
  clearRect,
  copyRect,
  deleteLines,
  editText,
  enterValue,
  getFormat,
  getRaw,
  insertLines,
  newWorkbook,
  pasteBlock,
  reorderRows,
  setFormat,
  setRaw,
  type Workbook,
} from '../src/lib/sheet/model';
import { adjustDecimals, formatNumeric, formatText, isDateFormat, isoFromSerial } from '../src/lib/sheet/numfmt';
import { readXlsx, writeXlsx } from '../src/lib/sheet/xlsx';

/** Builds a one-sheet workbook by typing rows of input. */
function typed(rows: string[][]): Workbook {
  const wb = newWorkbook();
  rows.forEach((line, r) => line.forEach((text, c) => enterValue(wb.sheets[0]!, r, c, text)));
  return wb;
}

const shown = (wb: Workbook, r: number, c: number): string => new Calc(wb).shown(0, r, c);
const result = (formula: string): string => shown(typed([[formula]]), 0, 0);

// Nothing here may depend on the time zone of the machine.
describe.each(['UTC', 'Asia/Tokyo', 'America/Los_Angeles', 'Pacific/Apia'])('dates in %s', (zone) => {
  const previous = process.env.TZ;
  beforeEach(() => {
    process.env.TZ = zone;
  });
  afterEach(() => {
    if (previous === undefined) delete process.env.TZ;
    else process.env.TZ = previous;
    vi.useRealTimers();
  });

  it('counts serial numbers like Excel, including 1900-02-29', () => {
    expect(serialFromYmd(1900, 1, 1)).toBe(1);
    expect(serialFromYmd(1900, 2, 28)).toBe(59);
    expect(serialFromYmd(1900, 2, 29)).toBe(60);
    expect(serialFromYmd(1900, 3, 1)).toBe(61);
    expect(serialFromYmd(2026, 12, 11)).toBe(46367);
    expect(serialFromYmd(9999, 12, 31)).toBe(2958465);
    expect(partsFromSerial(60)).toMatchObject({ year: 1900, month: 2, day: 29 });
    expect(partsFromSerial(46367)).toMatchObject({ year: 2026, month: 12, day: 11, weekday: 5 });
    // Dates around daylight saving changes survive a round trip.
    for (const [y, m, d] of [[2011, 12, 30], [2026, 3, 8], [2026, 11, 1]] as const) {
      expect(partsFromSerial(serialFromYmd(y, m, d))).toMatchObject({ year: y, month: m, day: d, hour: 0 });
    }
  });

  it('reads typed dates and times', () => {
    expect(parseDateInput('2026-12-11')).toEqual({ serial: 46367, format: 'yyyy-mm-dd' });
    expect(parseDateInput('2026/12/11')).toEqual({ serial: 46367, format: 'yyyy/m/d' });
    expect(parseDateInput('2026/01/05')).toEqual({ serial: 46027, format: 'yyyy/mm/dd' });
    expect(parseDateInput('2026/12/11 9:30')).toEqual({ serial: 46367 + 9.5 / 24, format: 'yyyy/m/d h:mm' });
    expect(parseDateInput('9:30')).toEqual({ serial: 9.5 / 24, format: 'h:mm' });
    expect(parseDateInput('25:00:00')?.format).toBe('[h]:mm:ss');
    for (const bad of ['2026-02-29', '2026-13-01', '1899-12-31', '12/11', '9:75', '2026-12-11x', '2026-12/11', '']) {
      expect(parseDateInput(bad)).toBeNull();
    }
  });

  it('stores typed dates as numbers and shows them as typed', () => {
    const wb = typed([['2026-12-11', '2026/12/11', '2026/12/11 9:30', '9:30']]);
    const sheet = wb.sheets[0]!;
    expect(getRaw(sheet, 0, 0)).toBe('46367');
    expect([0, 1, 2, 3].map((c) => shown(wb, 0, c))).toEqual(['2026-12-11', '2026/12/11', '2026/12/11 9:30', '9:30']);
    expect(computedRows(wb, 0)).toEqual([['2026-12-11', '2026-12-11', '2026-12-11 09:30:00', '09:30:00']]);
    expect(editText(sheet, 0, 0)).toBe('2026-12-11');
    expect(editText(sheet, 0, 2)).toBe('2026-12-11 09:30:00');
  });

  it('calculates with dates', () => {
    expect(result('=DATE(2026,12,11)')).toBe('2026-12-11');
    expect(result('=DATE(2026,13,1)-DATE(2026,12,1)')).toBe('31');
    expect(result('=DATE(1900,3,0)')).toBe('1900-02-29');
    expect(result('=YEAR("2026-12-11")*10000+MONTH(46367)*100+DAY(46367)')).toBe('20261211');
    expect(result('="2026-12-11"+30')).toBe('46397');
    expect(result('=TEXT("2026-12-11","yyyy/m/d")')).toBe('2026/12/11');
    expect(result('=TEXT(1234.5,"#,##0.00")')).toBe('1,234.50');
    expect(result('=TEXT("abc","0")')).toBe('abc');
  });

  it('gives TODAY and NOW on the calendar of this machine', () => {
    vi.useFakeTimers();
    vi.setSystemTime(new Date('2026-12-11T20:30:00Z'));
    const now = new Date();
    const day = serialFromYmd(now.getFullYear(), now.getMonth() + 1, now.getDate());
    expect(result('=TODAY()*1')).toBe(String(day));
    expect(result('=TODAY()')).toBe(isoFromSerial(day, 'yyyy-mm-dd'));
    expect(result('=TEXT(NOW(),"hh:mm")')).toBe(
      `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`,
    );
  });
});

describe('number formats', () => {
  it('shows numbers without changing them', () => {
    const cases: [number, string, string][] = [
      [1234567.891, '#,##0.00', '1,234,567.89'],
      [1.005, '0.00', '1.01'],
      [-1234, '"¥"#,##0;-"¥"#,##0', '-¥1,234'],
      [-1234, '[$¥-411]#,##0;[Red]\\-[$¥-411]#,##0', '-¥1,234'],
      [0.1234, '0.0%', '12.3%'],
      [0.5, '0%', '50%'],
      [1200, '#,##0"円"', '1,200円'],
      [-0.001, '0.00', '0.00'],
      [5, '000', '005'],
      [1234567, '#,##0,', '1,235'],
      [12345, '0.00E+00', '1.23E+04'],
      [0.5, '#.##', '.5'],
      [0, '#,##0;-#,##0;"-"', '-'],
      [-5, '#,##0_);(#,##0)', '(5)'],
      [7, 'General"件"', '7件'],
      [0.25, '# ?/?', '0.25'],
      [46367, 'yyyy"年"m"月"d"日"(aaa)', '2026年12月11日(金)'],
      [46367, '[$-411]ggge"年"m"月"d"日"', '令和8年12月11日'],
      [46367, 'd-mmm-yy', '11-Dec-26'],
      [46367.75, 'h:mm AM/PM', '6:00 PM'],
      [1.5, '[h]:mm', '36:00'],
      [46367.0000115, 'mm:ss.0', '00:01.0'],
      [-1, 'yyyy-mm-dd', '-1'],
    ];
    for (const [n, code, text] of cases) expect([code, formatNumeric(n, code)]).toEqual([code, text]);
    expect(formatText('abc', '0.00')).toBe('abc');
    expect(formatText('abc', '@" 様"')).toBe('abc 様');
  });

  it('recognizes date formats', () => {
    for (const code of ['yyyy-mm-dd', 'h:mm', '[h]:mm:ss', 'mm:ss.0', 'm"月"d"日"']) expect(isDateFormat(code)).toBe(true);
    for (const code of ['General', '0.00', '#,##0;[Red]-#,##0', '"days" 0', '0\\h', '@', '0.00E+00']) {
      expect(isDateFormat(code)).toBe(false);
    }
  });

  it('writes ISO text without losing a hidden time', () => {
    expect(isoFromSerial(46367, 'mmm-yy')).toBe('2026-12-11');
    expect(isoFromSerial(46367.5, 'yyyy-mm-dd')).toBe('2026-12-11 12:00:00');
    expect(isoFromSerial(46367, 'yyyy-mm-dd hh:mm')).toBe('2026-12-11 00:00:00');
    expect(isoFromSerial(46367.5, 'h:mm')).toBe('2026-12-11 12:00:00');
    expect(isoFromSerial(1.5, '[h]:mm')).toBe('36:00:00');
    expect(isoFromSerial(0, 'yyyy-mm-dd')).toBeNull();
    expect(isoFromSerial(0.5, '0.00')).toBeNull();
  });

  it('adds and removes decimal places', () => {
    expect(adjustDecimals('', 1, 1.5)).toBe('0.00');
    expect(adjustDecimals('', -1, 1.25)).toBe('0.0');
    expect(adjustDecimals('#,##0', 1, 0)).toBe('#,##0.0');
    expect(adjustDecimals('0.0', -1, 0)).toBe('0');
    expect(adjustDecimals('0%', 1, 0)).toBe('0.0%');
    expect(adjustDecimals('"¥"#,##0;-"¥"#,##0', 1, 0)).toBe('"¥"#,##0.0;-"¥"#,##0.0');
    expect(adjustDecimals('yyyy-mm-dd', 1, 0)).toBeNull();
    expect(adjustDecimals('@', 1, 0)).toBeNull();
  });
});

describe('formatted cells', () => {
  it('keeps what is typed into a text cell as text', () => {
    const wb = newWorkbook();
    const sheet = wb.sheets[0]!;
    const inputs = ['0012', '2026-12-11', '=1+1', 'TRUE', 'abc', "'x"];
    inputs.forEach((text, c) => {
      setFormat(sheet, 0, c, '@');
      enterValue(sheet, 0, c, text);
    });
    expect(inputs.map((_, c) => shown(wb, 0, c))).toEqual(['0012', '2026-12-11', '=1+1', 'TRUE', 'abc', 'x']);
    expect(inputs.slice(0, 5).map((_, c) => editText(sheet, 0, c))).toEqual(inputs.slice(0, 5));
    expect(computedRows(wb, 0)).toEqual([['0012', '2026-12-11', '=1+1', 'TRUE', 'abc', 'x']]);
  });

  it('does not change a value when a format is applied', () => {
    const wb = typed([['1234.5678', '=A1*2']]);
    for (const code of ['#,##0', '@', '0%']) {
      setFormat(wb.sheets[0]!, 0, 0, code);
      expect(shown(wb, 0, 1)).toBe('2469.1356');
      expect(computedRows(wb, 0)).toEqual([['1234.5678', '2469.1356']]);
    }
    setFormat(wb.sheets[0]!, 0, 0, '');
    setFormat(wb.sheets[0]!, 0, 0, 'General');
    expect(wb.sheets[0]!.formats).toEqual({});
  });

  it('moves formats with their cells', () => {
    const wb = typed([['2026-12-11', '1'], ['2026-12-12', '2']]);
    const sheet = wb.sheets[0]!;
    insertLines(wb, sheet, 'row', 0, 1);
    insertLines(wb, sheet, 'col', 0, 2);
    expect(getFormat(sheet, 1, 2)).toBe('yyyy-mm-dd');
    expect(getFormat(sheet, 0, 0)).toBe('');
    deleteLines(wb, sheet, 'col', 0, 2);
    deleteLines(wb, sheet, 'row', 0, 1);
    expect(sheet.formats).toEqual({ '0,0': 'yyyy-mm-dd', '1,0': 'yyyy-mm-dd' });
    deleteLines(wb, sheet, 'row', 0, 1);
    expect(sheet.formats).toEqual({ '0,0': 'yyyy-mm-dd' });
  });

  it('copies, cuts, clears and reorders with formats', () => {
    const wb = typed([['2026-12-11', '=A1+1'], ['7', '=A2+1']]);
    const sheet = wb.sheets[0]!;
    const clip = copyRect(sheet, { top: 0, left: 0, bottom: 0, right: 0 });
    pasteBlock(sheet, { top: 4, left: 0, bottom: 4, right: 0 }, clip.cells, clip.origin, clip.formats);
    expect(shown(wb, 4, 0)).toBe('2026-12-11');
    // A copied General cell replaces the format of its target.
    const plain = copyRect(sheet, { top: 1, left: 0, bottom: 1, right: 0 });
    pasteBlock(sheet, { top: 4, left: 0, bottom: 4, right: 0 }, plain.cells, plain.origin, plain.formats);
    expect(shown(wb, 4, 0)).toBe('7');

    reorderRows(sheet, { top: 0, left: 0, bottom: 1, right: 1 }, [1, 0]);
    expect([getRaw(sheet, 0, 0), getRaw(sheet, 0, 1), getFormat(sheet, 0, 0)]).toEqual(['7', '=A1+1', '']);
    expect([getRaw(sheet, 1, 0), getRaw(sheet, 1, 1), getFormat(sheet, 1, 0)]).toEqual(['46367', '=A2+1', 'yyyy-mm-dd']);

    clearRect(sheet, { top: 1, left: 0, bottom: 1, right: 0 });
    expect(getFormat(sheet, 1, 0)).toBe('yyyy-mm-dd');
    clearRect(sheet, { top: 1, left: 0, bottom: 1, right: 0 }, true);
    expect(getFormat(sheet, 1, 0)).toBe('');
  });

  it('reads pasted text like typed input', () => {
    const wb = newWorkbook();
    const sheet = wb.sheets[0]!;
    setFormat(sheet, 0, 0, '@');
    pasteBlock(sheet, { top: 0, left: 0, bottom: 0, right: 0 }, [['007', '2026/12/11']]);
    expect([shown(wb, 0, 0), getRaw(sheet, 0, 1)]).toEqual(['007', '46367']);
  });

  it('survives storage and backups, with or without formats', () => {
    const wb = typed([['2026-12-11']]);
    addSheet(wb, 'Plain');
    const [book] = parseBackup(writeBackup([{ name: 'B', createdAt: 1, updatedAt: 2, wb }]));
    expect(book!.wb.sheets[0]!.formats).toEqual({ '0,0': 'yyyy-mm-dd' });
    expect(book!.wb.sheets[1]!.formats).toBeUndefined();
    const damaged = structuredClone(wb);
    Object.assign(damaged.sheets[0]!.formats!, { x: '0', '1,1': 5 });
    expect(cleanWorkbook(damaged).sheets[0]!.formats).toEqual({ '0,0': 'yyyy-mm-dd' });
  });
});

describe('XLSX styles', () => {
  it('round-trips formats and values', () => {
    const wb = typed([['2026-12-11', '2026/12/11 9:30', '9:30', '1234.5', '=A1+1', 'x_x0041_y\rz']]);
    const sheet = wb.sheets[0]!;
    setFormat(sheet, 0, 3, '"¥"#,##0;-"¥"#,##0');
    setFormat(sheet, 0, 4, 'yyyy-mm-dd');
    setFormat(sheet, 1, 0, '@');
    enterValue(sheet, 1, 0, '0012');
    setFormat(sheet, 1, 1, '@');
    setRaw(sheet, 1, 1, '42');
    setFormat(sheet, 2, 5, '0.00%');
    const bytes = writeXlsx(wb);
    const styles = strFromU8(unzipSync(bytes)['xl/styles.xml']!);
    expect(styles).toContain('formatCode="yyyy-mm-dd"');
    expect(styles).toContain('numFmtId="49"');
    expect(strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!)).toMatch(/<c r="F3" s="\d+"\/>/);

    const back = readXlsx(bytes);
    expect(back.sheets[0]!.cells).toEqual(sheet.cells);
    expect(back.sheets[0]!.formats).toEqual(sheet.formats);
    expect(computedRows(back, 0)).toEqual(computedRows(wb, 0));
  });

  /** Parts laid out as Excel writes them: shared strings and many cell styles. */
  const excelFile = (sheetData: string, workbookPr = ''): Uint8Array =>
    zipSync({
      'xl/workbook.xml': strToU8(
        `<workbook>${workbookPr}<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      ),
      'xl/_rels/workbook.xml.rels': strToU8(
        `<Relationships><Relationship Id="rId1" Type="http://x/worksheet" Target="worksheets/sheet1.xml"/>` +
          `<Relationship Id="rId2" Type="http://x/styles" Target="styles.xml"/>` +
          `<Relationship Id="rId3" Type="http://x/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
      ),
      'xl/sharedStrings.xml': strToU8(
        `<sst count="2"><si><t>2026-12-11</t></si><si><t>line_x000D_end</t></si></sst>`,
      ),
      'xl/styles.xml': strToU8(
        `<styleSheet><numFmts count="3"><numFmt numFmtId="164" formatCode="yyyy&quot;年&quot;m&quot;月&quot;d&quot;日&quot;"/>` +
          `<numFmt numFmtId="165" formatCode="[$-F400]h:mm:ss\\ AM/PM"/><numFmt numFmtId="176" formatCode="#,##0.0_ "/></numFmts>` +
          `<cellStyleXfs count="1"><xf numFmtId="14"/></cellStyleXfs><cellXfs count="10">` +
          `<xf numFmtId="0"/><xf numFmtId="14" applyNumberFormat="1"/><xf numFmtId="22"/><xf numFmtId="20"><alignment/></xf>` +
          `<xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="176"/><xf numFmtId="49"/><xf numFmtId="46"/><xf numFmtId="0" borderId="1"/>` +
          `</cellXfs><dxfs><dxf><numFmt numFmtId="164" formatCode="0%"/></dxf></dxfs></styleSheet>`,
      ),
      'xl/worksheets/sheet1.xml': strToU8(`<worksheet><sheetData>${sheetData}</sheetData></worksheet>`),
    });

  it('reads files as Excel saves them', () => {
    const wb = readXlsx(
      excelFile(
        `<row r="1"><c r="A1" s="1"><v>46367</v></c><c r="B1" s="2"><v>46367.395833333336</v></c>` +
          `<c r="C1" s="3"><v>0.39583333333333331</v></c><c r="D1" s="4"><v>46367</v></c>` +
          `<c r="E1" s="5"><v>0.5</v></c><c r="F1" s="6"><v>1234.5</v></c><c r="G1" s="7" t="s"><v>0</v></c>` +
          `<c r="H1" s="8"><v>1.5</v></c><c r="I1" s="9"/></row>` +
          `<row r="2"><c r="A2" t="d"><v>2026-12-11</v></c><c r="B2" t="d" s="1"><v>2026-12-11T09:30:00.000Z</v></c>` +
          `<c r="C2" t="b"><v>1</v></c><c r="D2" t="e"><v>#DIV/0!</v></c>` +
          `<c r="E2" t="str"><f>"a"&amp;"b"</f><v>ab</v></c><c r="F2" t="inlineStr"><is><t>007</t></is></c>` +
          `<c r="G2" t="s"><v>1</v></c><c r="H2" s="1"><f>A1+1</f><v>46368</v></c></row>`,
      ),
    );
    const sheet = wb.sheets[0]!;
    expect(computedRows(wb, 0)).toEqual([
      ['2026-12-11', '2026-12-11 09:30:00', '09:30:00', '2026-12-11', '12:00:00', '1234.5', '2026-12-11', '36:00:00'],
      ['2026-12-11', '2026-12-11 09:30:00', 'TRUE', null, 'ab', '007', 'line\rend', '2026-12-12'],
    ]);
    expect(shown(wb, 0, 3)).toBe('2026年12月11日');
    expect(shown(wb, 0, 5)).toBe('1,234.5 ');
    expect(getRaw(sheet, 0, 6)).toBe('2026-12-11');
    expect(getRaw(sheet, 1, 3)).toBe('=#DIV/0!');
    expect(getFormat(sheet, 0, 8)).toBe('');
    // Nothing changes when written and read once more.
    expect(computedRows(readXlsx(writeXlsx(wb)), 0)).toEqual(computedRows(wb, 0));
  });

  it('keeps the dates of a 1904 workbook', () => {
    const wb = readXlsx(
      excelFile(
        `<row r="1"><c r="A1" s="1"><v>44905</v></c><c r="B1"><v>44905</v></c><c r="C1" s="8"><v>1.5</v></c></row>`,
        '<workbookPr date1904="1"/>',
      ),
    );
    expect(computedRows(wb, 0)).toEqual([['2026-12-11', '44905', '36:00:00']]);
  });
});

describe('CSV and tables', () => {
  it('adds a BOM to downloads only', () => {
    expect(toCsvFile([['名前']])).toBe(`${BOM}名前\r\n`);
    expect(BOM.charCodeAt(0)).toBe(0xfeff);
    expect(toCsv([['名前']])).toBe('名前\r\n');
    expect(parseCsv(toCsvFile([['名前', null]]))).toEqual([['名前', null]]);
  });

  it('keeps long digit strings exact', () => {
    const values = ['9007199254740993', '0.12345678901234567', '1e400', '1500000000000000000'];
    expect(values.map(asInput)).toEqual([`'${values[0]}`, `'${values[1]}`, `'${values[2]}`, values[3]]);
  });

  it('returns database dates unchanged through a sheet, CSV and a new table', async () => {
    const db = new PGlite();
    try {
      await db.exec(`CREATE TABLE visits (day date, at timestamp, note text);
        INSERT INTO visits VALUES ('2026-12-11', '2026-12-11 09:30:00.123456', '2026/1/5')`);
      const find = async (name: string) => (await readSchema(db)).find((t) => t.name === name)!;
      const source = await find('visits');
      const [row] = await allRows(db, source);
      const csv = await exportCsv(db, source);
      expect(csv.startsWith(`${BOM}day,at,note\r\n`)).toBe(true);

      const wb = newWorkbook();
      rowsToInputs(['day', 'at', 'note'], [[row!.day!, row!.at!, row!.note!]]).forEach((line, r) =>
        line.forEach((raw, c) => setRaw(wb.sheets[0]!, r, c, raw)),
      );
      expect(computedRows(wb, 0)[1]).toEqual(['2026-12-11', '2026-12-11 09:30:00.123456', '2026/1/5']);

      // A date typed in the sheet arrives in the table as ISO text.
      enterValue(wb.sheets[0]!, 2, 0, '2026/12/31');
      const name = await importCsv(db, 'copy.csv', toCsv(computedRows(wb, 0)));
      const copied = await allRows(db, await find(name));
      expect(copied.map((r) => r.day).sort()).toEqual(['2026-12-11', '2026-12-31']);
    } finally {
      await db.close();
    }
  });
});
