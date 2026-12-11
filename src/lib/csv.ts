/** `null` is an unquoted empty field, `''` a quoted one (same rule as PostgreSQL). */
export type CsvValue = string | null;

export function parseCsv(text: string): CsvValue[][] {
  const rows: CsvValue[][] = [];
  let row: CsvValue[] = [];
  let i = text.charCodeAt(0) === 0xfeff ? 1 : 0;
  while (i < text.length) {
    let value: CsvValue;
    if (text[i] === '"') {
      let s = '';
      i++;
      for (;;) {
        const q = text.indexOf('"', i);
        if (q < 0) throw new Error('CSV: unterminated quoted field');
        s += text.slice(i, q);
        i = q + 1;
        if (text[i] !== '"') break;
        s += '"';
        i++;
      }
      if (i < text.length && !',\r\n'.includes(text[i]!)) throw new Error('CSV: text after closing quote');
      value = s;
    } else {
      const from = i;
      while (i < text.length && !',\r\n'.includes(text[i]!)) i++;
      value = i === from ? null : text.slice(from, i);
    }
    row.push(value);
    if (text[i] === ',') {
      i++;
      if (i === text.length) row.push(null);
      continue;
    }
    if (text[i] === '\r') i++;
    if (text[i] === '\n') i++;
    // A blank line is noise unless the file has a single column.
    const blank = row.length === 1 && row[0] === null && (rows[0]?.length ?? 2) > 1;
    if (!blank) rows.push(row);
    row = [];
  }
  if (row.length) rows.push(row);
  return rows;
}

const cell = (v: CsvValue): string => {
  if (v === null) return '';
  return v === '' || v === '\\.' || /[",\r\n]/.test(v) ? `"${v.replaceAll('"', '""')}"` : v;
};

export const toCsv = (rows: CsvValue[][]): string => rows.map((r) => `${r.map(cell).join(',')}\r\n`).join('');

export const BOM = String.fromCharCode(0xfeff);

/** CSV for download. The BOM makes Excel on Windows read it as UTF-8. */
export const toCsvFile = (rows: CsvValue[][]): string => BOM + toCsv(rows);
