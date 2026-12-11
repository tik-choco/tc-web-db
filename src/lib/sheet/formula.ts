/** Tokenizer, parser and reference rewriting for spreadsheet formulas (text after the leading `=`). */

export interface CellRef {
  row: number;
  col: number;
  absRow: boolean;
  absCol: boolean;
}

/** A reference as written: optional sheet, a cell, and the far corner of a range. */
export interface RefSpan {
  sheet: string | null;
  a: CellRef;
  b: CellRef | null;
}

export type Node =
  | { k: 'num'; v: number }
  /** `omitted` marks an argument left out, as in `F(a,,b)`; it reads as empty text. */
  | { k: 'str'; v: string; omitted?: boolean }
  | { k: 'bool'; v: boolean }
  | { k: 'err'; v: string }
  | { k: 'ref'; ref: RefSpan }
  | { k: 'unary'; op: '-' | '+'; x: Node }
  | { k: 'pct'; x: Node }
  | { k: 'bin'; op: string; a: Node; b: Node }
  | { k: 'call'; name: string; args: Node[] };

export class FormulaError extends Error {}

type Token =
  | { t: 'num'; v: number; from: number; to: number }
  | { t: 'str'; v: string; from: number; to: number }
  | { t: 'err'; v: string; from: number; to: number }
  | { t: 'name'; v: string; from: number; to: number }
  | { t: 'ref'; sheet: string | null; ref: CellRef; from: number; to: number }
  | { t: 'op'; v: string; from: number; to: number };

export const ERRORS = ['#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#N/A', '#NUM!', '#NULL!', '#CIRC!', '#ERROR!'];

export const colName = (col: number): string => {
  let s = '';
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};

export const colIndex = (name: string): number =>
  [...name.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;

/** Largest addressable cell, as in Excel. */
export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w.(!])/;

export function parseCell(text: string): CellRef | null {
  const m = CELL.exec(text);
  if (!m || m[0].length !== text.length) return null;
  const col = colIndex(m[2]!);
  const row = Number(m[4]) - 1;
  if (row < 0 || row >= MAX_ROWS || col >= MAX_COLS) return null;
  return { row, col, absCol: m[1] === '$', absRow: m[3] === '$' };
}

export const formatCell = (r: CellRef): string =>
  `${r.absCol ? '$' : ''}${colName(r.col)}${r.absRow ? '$' : ''}${r.row + 1}`;

/** Sheet names that could be mistaken for something else must be quoted. */
export const quoteSheet = (name: string): string =>
  /^[A-Za-z_\u0080-￿][\w.\u0080-￿]*$/.test(name) && !parseCell(name) && !/^(true|false)$/i.test(name)
    ? name
    : `'${name.replaceAll("'", "''")}'`;

export const formatRef = (span: RefSpan): string =>
  (span.sheet !== null ? `${quoteSheet(span.sheet)}!` : '') +
  formatCell(span.a) +
  (span.b ? `:${formatCell(span.b)}` : '');

function tokenize(src: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i]!;
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    const from = i;
    const rest = src.slice(i);
    let m: RegExpExecArray | null;
    let sheet: string | null = null;
    if (ch === "'") {
      let name = '';
      i++;
      for (;;) {
        const q = src.indexOf("'", i);
        if (q < 0) throw new FormulaError('unterminated sheet name');
        name += src.slice(i, q);
        i = q + 1;
        if (src[i] !== "'") break;
        name += "'";
        i++;
      }
      if (src[i] !== '!') throw new FormulaError('expected !');
      i++;
      sheet = name;
    } else if ((m = /^([A-Za-z_\u0080-￿][\w.\u0080-￿]*)!/.exec(rest))) {
      sheet = m[1]!;
      i += m[0].length;
    }
    if (sheet !== null) {
      const after = src.slice(i);
      const err = /^#REF!/i.exec(after);
      if (err) {
        tokens.push({ t: 'err', v: '#REF!', from, to: (i += err[0].length) });
        continue;
      }
      const cell = CELL.exec(after);
      const ref = cell && parseCell(cell[0]);
      if (!cell || !ref) throw new FormulaError('expected a cell after the sheet name');
      i += cell[0].length;
      tokens.push({ t: 'ref', sheet, ref, from, to: i });
      continue;
    }
    if (ch === '"') {
      let s = '';
      i++;
      for (;;) {
        const q = src.indexOf('"', i);
        if (q < 0) throw new FormulaError('unterminated string');
        s += src.slice(i, q);
        i = q + 1;
        if (src[i] !== '"') break;
        s += '"';
        i++;
      }
      tokens.push({ t: 'str', v: s, from, to: i });
    } else if ((m = /^(\d+\.?\d*|\.\d+)(e[+-]?\d+)?/i.exec(rest))) {
      i += m[0].length;
      tokens.push({ t: 'num', v: Number(m[0]), from, to: i });
    } else if (ch === '#') {
      const code = ERRORS.find((e) => rest.toUpperCase().startsWith(e));
      if (!code) throw new FormulaError('unknown error literal');
      i += code.length;
      tokens.push({ t: 'err', v: code, from, to: i });
    } else if ((m = CELL.exec(rest)) && parseCell(m[0])) {
      i += m[0].length;
      tokens.push({ t: 'ref', sheet: null, ref: parseCell(m[0])!, from, to: i });
    } else if ((m = /^[A-Za-z_][\w.]*/.exec(rest))) {
      i += m[0].length;
      tokens.push({ t: 'name', v: m[0].toUpperCase().replace(/^_XLFN\./, ''), from, to: i });
    } else if ((m = /^(<>|<=|>=|[-+*/^&=<>%(),:])/.exec(rest))) {
      i += m[0].length;
      tokens.push({ t: 'op', v: m[0], from, to: i });
    } else {
      throw new FormulaError(`unexpected ${ch}`);
    }
  }
  return tokens;
}

/** Joins `A1` `:` `B2` into one reference span with its source position. */
function spans(tokens: Token[]): { span: RefSpan; from: number; to: number }[] {
  const found: { span: RefSpan; from: number; to: number }[] = [];
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i]!;
    if (tok.t !== 'ref') continue;
    const colon = tokens[i + 1];
    const end = tokens[i + 2];
    if (colon?.t === 'op' && colon.v === ':' && end?.t === 'ref' && end.sheet === null) {
      found.push({ span: { sheet: tok.sheet, a: tok.ref, b: end.ref }, from: tok.from, to: end.to });
      i += 2;
    } else {
      found.push({ span: { sheet: tok.sheet, a: tok.ref, b: null }, from: tok.from, to: tok.to });
    }
  }
  return found;
}

const PRECEDENCE: Record<string, number> = {
  '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1,
  '&': 2,
  '+': 3, '-': 3,
  '*': 4, '/': 4,
  '^': 5,
};

export function parseFormula(src: string): Node {
  const tokens = tokenize(src);
  let pos = 0;
  const peek = (): Token | undefined => tokens[pos];
  const isOp = (v: string): boolean => {
    const tok = peek();
    return tok?.t === 'op' && tok.v === v;
  };
  const expect = (v: string): void => {
    if (!isOp(v)) throw new FormulaError(`expected ${v}`);
    pos++;
  };

  const primary = (): Node => {
    const tok = tokens[pos++];
    if (!tok) throw new FormulaError('unexpected end');
    switch (tok.t) {
      case 'num':
        return { k: 'num', v: tok.v };
      case 'str':
        return { k: 'str', v: tok.v };
      case 'err':
        return { k: 'err', v: tok.v };
      case 'ref': {
        if (isOp(':')) {
          pos++;
          const end = tokens[pos++];
          if (end?.t !== 'ref' || end.sheet !== null) throw new FormulaError('bad range');
          return { k: 'ref', ref: { sheet: tok.sheet, a: tok.ref, b: end.ref } };
        }
        return { k: 'ref', ref: { sheet: tok.sheet, a: tok.ref, b: null } };
      }
      case 'name': {
        if (isOp('(')) {
          pos++;
          const args: Node[] = [];
          if (!isOp(')')) {
            for (;;) {
              args.push(isOp(',') || isOp(')') ? { k: 'str', v: '', omitted: true } : expression(0));
              if (!isOp(',')) break;
              pos++;
            }
          }
          expect(')');
          return { k: 'call', name: tok.v, args };
        }
        if (tok.v === 'TRUE' || tok.v === 'FALSE') return { k: 'bool', v: tok.v === 'TRUE' };
        return { k: 'err', v: '#NAME?' };
      }
      case 'op':
        if (tok.v === '(') {
          const inner = expression(0);
          expect(')');
          return inner;
        }
        if (tok.v === '-' || tok.v === '+') return { k: 'unary', op: tok.v, x: postfix(primary()) };
        throw new FormulaError(`unexpected ${tok.v}`);
    }
  };

  const postfix = (node: Node): Node => {
    while (isOp('%')) {
      pos++;
      node = { k: 'pct', x: node };
    }
    return node;
  };

  // Excel binds unary minus tighter than ^, so -2^2 is 4.
  const expression = (min: number): Node => {
    let left = postfix(primary());
    for (;;) {
      const tok = peek();
      if (tok?.t !== 'op') break;
      const prec = PRECEDENCE[tok.v];
      // All binary operators are left-associative, ^ included.
      if (prec === undefined || prec <= min) break;
      pos++;
      left = { k: 'bin', op: tok.v, a: left, b: expression(prec) };
    }
    return left;
  };

  const node = expression(0);
  if (pos < tokens.length) throw new FormulaError('unexpected input');
  return node;
}

/**
 * Rewrites every reference in a formula. The callback returns the new span,
 * or null for a reference that no longer exists (written as `#REF!`).
 * Returns the original text when the formula does not parse.
 */
export function rewriteRefs(src: string, fn: (span: RefSpan) => RefSpan | null): string {
  let tokens: Token[];
  try {
    tokens = tokenize(src);
  } catch {
    return src;
  }
  let out = '';
  let last = 0;
  for (const { span, from, to } of spans(tokens)) {
    const next = fn(span);
    out += src.slice(last, from) + (next ? formatRef(next) : '#REF!');
    last = to;
  }
  return out + src.slice(last);
}

/** Shifts relative parts of references, as when a formula is copied to another cell. */
export function shiftFormula(src: string, rows: number, cols: number): string {
  const move = (r: CellRef): CellRef | null => {
    const row = r.absRow ? r.row : r.row + rows;
    const col = r.absCol ? r.col : r.col + cols;
    return row < 0 || col < 0 || row >= MAX_ROWS || col >= MAX_COLS ? null : { ...r, row, col };
  };
  return rewriteRefs(src, (span) => {
    const a = move(span.a);
    const b = span.b && move(span.b);
    if (!a || (span.b && !b)) return null;
    return { sheet: span.sheet, a, b };
  });
}
