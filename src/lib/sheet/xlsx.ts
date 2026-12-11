/** Minimal XLSX (Office Open XML) reading and writing: sheet names, values, formulas and number formats. */
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { CellError, Calc, literal } from './calc';
import { parseDateInput } from './date';
import { ERRORS, colIndex, colName, shiftFormula } from './formula';
import {
  ensureSize,
  newSheet,
  parseKey,
  setFormat,
  setSize,
  sizesOf,
  uniqueSheetName,
  type Axis,
  type Sheet,
  type Workbook,
} from './model';
import { hasDatePart } from './numfmt';

const MAX_READ_ROWS = 100_000;
const MAX_READ_COLS = 1_000;

const escapeXml = (s: string): string =>
  s
    // Control characters are not allowed in XML 1.0.
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');

const unescapeXml = (s: string): string =>
  s.replace(/&(amp|lt|gt|quot|apos|#\d+|#x[\da-f]+);/gi, (whole, name: string) => {
    const lower = name.toLowerCase();
    if (lower.startsWith('#x')) return String.fromCodePoint(parseInt(lower.slice(2), 16));
    if (lower.startsWith('#')) return String.fromCodePoint(Number(lower.slice(1)));
    return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[lower] ?? whole;
  });

/** Excel measures column widths in characters and row heights in points. */
const widthToPx = (width: number): number => Math.round(width * 7 + 5);
const pxToWidth = (px: number): number => Math.round(((px - 5) / 7) * 10_000) / 10_000;
const ptToPx = (pt: number): number => Math.round((pt * 4) / 3);
const pxToPt = (px: number): number => (px * 3) / 4;

const sizeEntries = (sheet: Sheet, axis: Axis): [number, number][] =>
  Object.entries(sizesOf(sheet, axis))
    .map(([k, px]): [number, number] => [Number(k), px])
    .sort((a, b) => a[0] - b[0]);

const colsXml = (sheet: Sheet): string => {
  const cols = sizeEntries(sheet, 'col')
    .map(([c, px]) => `<col min="${c + 1}" max="${c + 1}" width="${pxToWidth(px)}" customWidth="1"/>`)
    .join('');
  return cols && `<cols>${cols}</cols>`;
};

/** Cell text: control characters travel as `_xHHHH_`, so a literal one has to be escaped. */
const escapeText = (s: string): string =>
  escapeXml(
    s
      .replace(/_(?=x[\da-f]{4}_)/gi, '_x005F_')
      .replace(/[\u0000-\u0008\u000b-\u001f]/g, (ch) => `_x${ch.charCodeAt(0).toString(16).padStart(4, '0').toUpperCase()}_`),
  );

const unescapeText = (s: string): string =>
  s.replace(/_x([\da-f]{4})_/gi, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)));

/** Format codes that Excel knows by number. */
const BUILTIN_FORMATS: Record<number, string> = {
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"¥"#,##0;"¥"-#,##0',
  6: '"¥"#,##0;[Red]"¥"-#,##0',
  7: '"¥"#,##0.00;"¥"-#,##0.00',
  8: '"¥"#,##0.00;[Red]"¥"-#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'yyyy/m/d',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'yyyy/m/d h:mm',
  // 27–36 and 50–58 are the date formats of Japanese Excel.
  27: '[$-411]ge.m.d',
  28: '[$-411]ggge"年"m"月"d"日"',
  29: '[$-411]ggge"年"m"月"d"日"',
  30: 'm/d/yy',
  31: 'yyyy"年"m"月"d"日"',
  32: 'h"時"mm"分"',
  33: 'h"時"mm"分"ss"秒"',
  34: 'yyyy"年"m"月"',
  35: 'm"月"d"日"',
  36: '[$-411]ge.m.d',
  37: '#,##0;-#,##0',
  38: '#,##0;[Red]-#,##0',
  39: '#,##0.00;-#,##0.00',
  40: '#,##0.00;[Red]-#,##0.00',
  41: '_ * #,##0_ ;_ * -#,##0_ ;_ * "-"_ ;_ @_ ',
  42: '_ "¥"* #,##0_ ;_ "¥"* -#,##0_ ;_ "¥"* "-"_ ;_ @_ ',
  43: '_ * #,##0.00_ ;_ * -#,##0.00_ ;_ * "-"??_ ;_ @_ ',
  44: '_ "¥"* #,##0.00_ ;_ "¥"* -#,##0.00_ ;_ "¥"* "-"??_ ;_ @_ ',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mm:ss.0',
  48: '##0.0E+0',
  49: '@',
  50: '[$-411]ge.m.d',
  51: '[$-411]ggge"年"m"月"d"日"',
  52: 'yyyy"年"m"月"',
  53: 'm"月"d"日"',
  54: '[$-411]ggge"年"m"月"d"日"',
  55: 'yyyy"年"m"月"',
  56: 'm"月"d"日"',
  57: '[$-411]ge.m.d',
  58: '[$-411]ggge"年"m"月"d"日"',
};

/** Built-ins that mean the same in every locale, safe to write by number. */
const WRITE_AS_BUILTIN = [1, 2, 3, 4, 9, 10, 11, 20, 21, 45, 46, 49];

/** `styles.xml` for the format codes in use; a cell refers to code `i` with `s="i + 1"`. */
function stylesXml(codes: string[]): string {
  const custom: string[] = [];
  const xfs = codes.map((code) => {
    let id = WRITE_AS_BUILTIN.find((n) => BUILTIN_FORMATS[n] === code);
    if (id === undefined) {
      id = 164 + custom.length;
      custom.push(`<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`);
    }
    return `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`;
  });
  return (
    `<styleSheet xmlns="${MAIN_NS}">` +
    (custom.length ? `<numFmts count="${custom.length}">${custom.join('')}</numFmts>` : '') +
    `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
    `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
    `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${xfs.length + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${xfs.join('')}</cellXfs>` +
    `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`
  );
}

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** Functions newer than Excel 2007 are stored with `_xlfn.`; without it Excel shows #NAME?. */
const NEWER = /("(?:[^"]|"")*"|'(?:[^']|'')*')|(?<![\w.])(?:CONCAT|IFNA|IFS|STDEV\.[SP]|VAR\.[SP]|TEXTJOIN|XLOOKUP)(?=\()/gi;
const prefixFunctions = (formula: string): string =>
  formula.replace(NEWER, (all, quoted?: string) => quoted ?? `_xlfn.${all}`);

export function writeXlsx(wb: Workbook): Uint8Array<ArrayBuffer> {
  const calc = new Calc(wb);
  const files: Record<string, Uint8Array> = {};
  const put = (path: string, xml: string): void => {
    files[path] = strToU8(XML + xml);
  };

  put(
    '[Content_Types].xml',
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
      wb.sheets
        .map(
          (_, i) =>
            `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
        )
        .join('') +
      `</Types>`,
  );
  put(
    '_rels/.rels',
    `<Relationships xmlns="${PKG_REL_NS}"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );
  put(
    'xl/workbook.xml',
    `<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><bookViews><workbookView activeTab="${wb.active}"/></bookViews><sheets>` +
      wb.sheets.map((s, i) => `<sheet name="${escapeXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
      // Excel recalculates on open, since only our own results are cached.
      `</sheets><calcPr fullCalcOnLoad="1"/></workbook>`,
  );
  put(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${PKG_REL_NS}">` +
      wb.sheets
        .map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL_NS}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`)
        .join('') +
      `<Relationship Id="rId${wb.sheets.length + 1}" Type="${REL_NS}/styles" Target="styles.xml"/></Relationships>`,
  );
  const codes = [...new Set(wb.sheets.flatMap((s) => Object.values(s.formats ?? {})))];
  const styleOf = new Map(codes.map((code, i) => [code, i + 1]));
  put('xl/styles.xml', stylesXml(codes));

  wb.sheets.forEach((sheet, index) => {
    const rows = new Map<number, [number, string][]>();
    // Formatted cells are written even when empty.
    for (const k of new Set([...Object.keys(sheet.cells), ...Object.keys(sheet.formats ?? {})])) {
      const [r, c] = parseKey(k);
      if (!rows.has(r)) rows.set(r, []);
      rows.get(r)!.push([c, sheet.cells[k] ?? '']);
    }
    // A row with its own height is written even when it holds no cells.
    const heights = new Map(sizeEntries(sheet, 'row'));
    for (const r of heights.keys()) if (!rows.has(r)) rows.set(r, []);
    const body = [...rows.entries()]
      .sort((a, b) => a[0] - b[0])
      .map(([r, cells]) => {
        const xml = cells
          .sort((a, b) => a[0] - b[0])
          .map(([c, raw]) => {
            const style = styleOf.get(sheet.formats?.[`${r},${c}`] ?? '');
            const ref = `r="${colName(c)}${r + 1}"${style ? ` s="${style}"` : ''}`;
            if (raw === '') return `<c ${ref}/>`;
            if (raw.startsWith('=')) {
              const v = calc.value(index, r, c);
              const f = `<f>${escapeXml(prefixFunctions(raw.slice(1)))}</f>`;
              if (typeof v === 'number') return `<c ${ref}>${f}<v>${v}</v></c>`;
              if (typeof v === 'boolean') return `<c ${ref} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
              if (v instanceof CellError) return `<c ${ref} t="e">${f}<v>${escapeXml(v.code)}</v></c>`;
              return `<c ${ref} t="str">${f}<v>${escapeText(v ?? '')}</v></c>`;
            }
            const v = literal(raw);
            if (typeof v === 'number' && Number.isFinite(v)) return `<c ${ref}><v>${v}</v></c>`;
            if (typeof v === 'boolean') return `<c ${ref} t="b"><v>${v ? 1 : 0}</v></c>`;
            const text = typeof v === 'string' ? v : raw;
            return `<c ${ref} t="inlineStr"><is><t xml:space="preserve">${escapeText(text)}</t></is></c>`;
          })
          .join('');
        const height = heights.get(r);
        const size = height === undefined ? '' : ` ht="${pxToPt(height)}" customHeight="1"`;
        return `<row r="${r + 1}"${size}>${xml}</row>`;
      })
      .join('');
    put(
      `xl/worksheets/sheet${index + 1}.xml`,
      `<worksheet xmlns="${MAIN_NS}">${colsXml(sheet)}<sheetData>${body}</sheetData></worksheet>`,
    );
  });

  return zipSync(files) as Uint8Array<ArrayBuffer>;
}

// --- reading ---

const attr = (attrs: string, name: string): string | null => {
  const m = new RegExp(`(?:^|\\s)${name}\\s*=\\s*("([^"]*)"|'([^']*)')`).exec(attrs);
  return m ? unescapeXml(m[2] ?? m[3] ?? '') : null;
};

/** Text of all `<t>` elements, which covers plain and rich text. */
const texts = (xml: string): string =>
  [...xml.matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g)]
    .map((m) => unescapeText(unescapeXml(m[1]!)))
    .join('');

/** Removes phonetic guides (furigana), which are not part of the text. */
const withoutPhonetic = (xml: string): string => xml.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '');

const resolve = (base: string, target: string): string => {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const part of target.split('/')) {
    if (part === '..') parts.pop();
    else if (part !== '.') parts.push(part);
  }
  return parts.join('/');
};

const ELEMENT = (tag: string): RegExp =>
  new RegExp(`<(?:\\w+:)?${tag}\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/(?:\\w+:)?${tag}>)`, 'g');

const isTrue = (value: string | null): boolean => value === '1' || value === 'true';

function readWidths(sheet: Sheet, xml: string): void {
  for (const m of xml.matchAll(ELEMENT('col'))) {
    const min = Number(attr(m[1]!, 'min'));
    let max = Number(attr(m[1]!, 'max'));
    const width = Number(attr(m[1]!, 'width'));
    if (!(min >= 1 && max >= min && width > 0)) continue;
    // A range running to the right edge formats "all other columns": only the shown ones are kept.
    if (max > MAX_READ_COLS) max = sheet.cols;
    for (let c = min - 1; c < max; c++) setSize(sheet, 'col', c, widthToPx(width));
    ensureSize(sheet, 0, max);
  }
}

const quoteText = (s: string): string => (literal(s) === s && !s.startsWith('=') ? s : `'${s}`);

/** The format code of each cell style (`s` attribute); `''` is General. */
function readStyles(xml: string): string[] {
  const part = (tag: string): string =>
    new RegExp(`<(?:\\w+:)?${tag}\\b[^>]*?>([\\s\\S]*?)<\\/(?:\\w+:)?${tag}>`).exec(xml)?.[1] ?? '';
  const codes = new Map(Object.entries(BUILTIN_FORMATS).map(([id, code]) => [Number(id), code]));
  // Only the list of the workbook: conditional styles have `numFmt` elements of their own.
  for (const m of part('numFmts').matchAll(ELEMENT('numFmt'))) {
    const code = attr(m[1]!, 'formatCode');
    if (code !== null) codes.set(Number(attr(m[1]!, 'numFmtId')), /^general$/i.test(code) ? '' : code);
  }
  return [...part('cellXfs').matchAll(ELEMENT('xf'))].map((m) => codes.get(Number(attr(m[1]!, 'numFmtId'))) ?? '');
}

/** Workbooks made on old Macs count days from 1904. */
const DAYS_1904 = 1462;

export function readXlsx(data: Uint8Array): Workbook {
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(data);
  } catch {
    throw new Error('XLSX: not a valid file');
  }
  const read = (path: string): string | null => (files[path] ? strFromU8(files[path]) : null);
  const workbookXml = read('xl/workbook.xml');
  if (!workbookXml) throw new Error('XLSX: workbook not found');

  const rels = new Map<string, string>();
  const parts = new Map<string, string>();
  for (const m of (read('xl/_rels/workbook.xml.rels') ?? '').matchAll(ELEMENT('Relationship'))) {
    const id = attr(m[1]!, 'Id');
    const target = attr(m[1]!, 'Target');
    if (!id || !target) continue;
    const path = resolve('xl/workbook.xml', target);
    rels.set(id, path);
    const type = attr(m[1]!, 'Type')?.split('/').pop();
    if (type) parts.set(type, path);
  }

  const shared = [...(read(parts.get('sharedStrings') ?? 'xl/sharedStrings.xml') ?? '').matchAll(ELEMENT('si'))].map((m) =>
    texts(withoutPhonetic(m[2] ?? '')),
  );
  const styles = readStyles(read(parts.get('styles') ?? 'xl/styles.xml') ?? '');
  const date1904 = /<(?:\w+:)?workbookPr\b[^>]*?\bdate1904\s*=\s*["'](1|true)["']/.test(workbookXml);

  const wb: Workbook = { version: 1, sheets: [], active: 0 };
  for (const m of workbookXml.matchAll(ELEMENT('sheet'))) {
    const name = attr(m[1]!, 'name') ?? '';
    const id = attr(m[1]!, 'r:id') ?? attr(m[1]!, 'id');
    const xml = id && rels.has(id) ? read(rels.get(id)!) : null;
    // Chart sheets and missing parts are skipped.
    if (xml === null) continue;
    const sheet = newSheet(uniqueSheetName(wb, name));
    wb.sheets.push(sheet);

    const sharedFormulas = new Map<string, { src: string; row: number; col: number }>();
    let rowIndex = -1;
    for (const rowMatch of xml.matchAll(ELEMENT('row'))) {
      const r = attr(rowMatch[1]!, 'r');
      rowIndex = r ? Number(r) - 1 : rowIndex + 1;
      if (rowIndex >= MAX_READ_ROWS) break;
      const ht = Number(attr(rowMatch[1]!, 'ht'));
      if (ht > 0 && isTrue(attr(rowMatch[1]!, 'customHeight'))) {
        setSize(sheet, 'row', rowIndex, ptToPx(ht));
        ensureSize(sheet, rowIndex + 1, 0);
      }
      let colIdx = -1;
      for (const cell of (rowMatch[2] ?? '').matchAll(ELEMENT('c'))) {
        const ref = attr(cell[1]!, 'r');
        const pos = ref && /^([A-Z]+)(\d+)$/i.exec(ref);
        colIdx = pos ? colIndex(pos[1]!) : colIdx + 1;
        const row = pos ? Number(pos[2]) - 1 : rowIndex;
        if (colIdx >= MAX_READ_COLS) continue;
        const inner = cell[2] ?? '';
        const type = attr(cell[1]!, 't') ?? 'n';
        const formula = /<(?:\w+:)?f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?f>)/.exec(inner);
        const value = /<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/.exec(inner);
        const v = value ? unescapeXml(value[1]!) : '';

        let raw = '';
        let src = formula?.[2] !== undefined ? unescapeXml(formula[2]) : '';
        const si = formula ? attr(formula[1]!, 'si') : null;
        if (formula && attr(formula[1]!, 't') === 'shared' && si !== null) {
          if (src) sharedFormulas.set(si, { src, row, col: colIdx });
          else {
            const master = sharedFormulas.get(si);
            if (master) src = shiftFormula(master.src, row - master.row, colIdx - master.col);
          }
        }
        if (src) raw = `=${src.replace(/_xlfn\./gi, '')}`;
        else if (type === 's') raw = quoteText(shared[Number(v)] ?? '');
        else if (type === 'inlineStr') raw = quoteText(texts(withoutPhonetic(inner)));
        else if (type === 'str') raw = quoteText(unescapeText(v));
        else if (type === 'b') raw = v === '1' || v === 'true' ? 'TRUE' : 'FALSE';
        else if (type === 'e') raw = ERRORS.includes(v) ? `=${v}` : v;
        else raw = v;

        let format = styles[Number(attr(cell[1]!, 's') ?? 0)] ?? '';
        if (!src && type === 'd') {
          const date = parseDateInput(v.replace(/(Z|[+-]\d\d:\d\d)$/, ''));
          if (date) {
            raw = String(date.serial);
            format ||= date.format;
          } else if (v) raw = quoteText(v);
        } else if (!src && type === 'n' && raw !== '' && date1904 && hasDatePart(format)) {
          raw = String(Number(raw) + DAYS_1904);
        }

        if (raw !== '') sheet.cells[`${row},${colIdx}`] = raw;
        if (format) setFormat(sheet, row, colIdx, format);
        if (raw !== '' || format) ensureSize(sheet, row + 1, colIdx + 1);
      }
    }
    readWidths(sheet, xml);
  }
  if (!wb.sheets.length) throw new Error('XLSX: no worksheets');
  const active = /<(?:\w+:)?workbookView\b[^>]*?\bactiveTab\s*=\s*"(\d+)"/.exec(workbookXml);
  wb.active = Math.min(Number(active?.[1] ?? 0), wb.sheets.length - 1);
  return wb;
}
