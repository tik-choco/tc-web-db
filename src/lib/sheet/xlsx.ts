/** Minimal XLSX (Office Open XML) reading and writing: sheet names, values and formulas only. */
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { CellError, Calc, literal } from './calc';
import { ERRORS, colIndex, colName, shiftFormula } from './formula';
import { ensureSize, newSheet, parseKey, uniqueSheetName, type Workbook } from './model';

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

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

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
  put(
    'xl/styles.xml',
    `<styleSheet xmlns="${MAIN_NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
      `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
      `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      `<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>` +
      `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`,
  );

  wb.sheets.forEach((sheet, index) => {
    const rows = new Map<number, [number, string][]>();
    for (const [k, raw] of Object.entries(sheet.cells)) {
      const [r, c] = parseKey(k);
      if (!rows.has(r)) rows.set(r, []);
      rows.get(r)!.push([c, raw]);
    }
    const body = [...rows.entries()]
      .sort((a, b) => a[0] - b[0])
      .map(([r, cells]) => {
        const xml = cells
          .sort((a, b) => a[0] - b[0])
          .map(([c, raw]) => {
            const ref = `${colName(c)}${r + 1}`;
            if (raw.startsWith('=')) {
              const v = calc.value(index, r, c);
              const f = `<f>${escapeXml(raw.slice(1))}</f>`;
              if (typeof v === 'number') return `<c r="${ref}">${f}<v>${v}</v></c>`;
              if (typeof v === 'boolean') return `<c r="${ref}" t="b">${f}<v>${v ? 1 : 0}</v></c>`;
              if (v instanceof CellError) return `<c r="${ref}" t="e">${f}<v>${escapeXml(v.code)}</v></c>`;
              return `<c r="${ref}" t="str">${f}<v>${escapeXml(v ?? '')}</v></c>`;
            }
            const v = literal(raw);
            if (typeof v === 'number') return `<c r="${ref}"><v>${v}</v></c>`;
            if (typeof v === 'boolean') return `<c r="${ref}" t="b"><v>${v ? 1 : 0}</v></c>`;
            return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(String(v ?? ''))}</t></is></c>`;
          })
          .join('');
        return `<row r="${r + 1}">${xml}</row>`;
      })
      .join('');
    put(`xl/worksheets/sheet${index + 1}.xml`, `<worksheet xmlns="${MAIN_NS}"><sheetData>${body}</sheetData></worksheet>`);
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
  [...xml.matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g)].map((m) => unescapeXml(m[1]!)).join('');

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

const quoteText = (s: string): string => (literal(s) === s && !s.startsWith('=') ? s : `'${s}`);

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
  for (const m of (read('xl/_rels/workbook.xml.rels') ?? '').matchAll(ELEMENT('Relationship'))) {
    const id = attr(m[1]!, 'Id');
    const target = attr(m[1]!, 'Target');
    if (id && target) rels.set(id, resolve('xl/workbook.xml', target));
  }

  const shared = [...(read('xl/sharedStrings.xml') ?? '').matchAll(ELEMENT('si'))].map((m) =>
    texts(withoutPhonetic(m[2] ?? '')),
  );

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
        else if (type === 'str') raw = quoteText(v);
        else if (type === 'b') raw = v === '1' ? 'TRUE' : 'FALSE';
        else if (type === 'e') raw = ERRORS.includes(v) ? `=${v}` : v;
        else raw = v;

        if (raw !== '') {
          sheet.cells[`${row},${colIdx}`] = raw;
          ensureSize(sheet, row + 1, colIdx + 1);
        }
      }
    }
  }
  if (!wb.sheets.length) throw new Error('XLSX: no worksheets');
  const active = /<(?:\w+:)?workbookView\b[^>]*?\bactiveTab\s*=\s*"(\d+)"/.exec(workbookXml);
  wb.active = Math.min(Number(active?.[1] ?? 0), wb.sheets.length - 1);
  return wb;
}
