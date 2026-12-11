import { DAY_MS, MAX_SERIAL, parseDateInput, partsFromSerial, serialFromYmd } from './date';
import { FormulaError, parseFormula, type Node, type RefSpan } from './formula';
import { findSheet, getFormat, getRaw, parseKey, type Sheet, type Workbook } from './model';
import { formatNumber, formatNumeric, formatText, isoFromSerial } from './numfmt';

export { formatNumber };

export class CellError {
  constructor(readonly code: string) {}
}

/** `null` is an empty cell. */
export type Value = number | string | boolean | CellError | null;

type Arg = Value | { range: Value[][] };

const err = (code: string): CellError => new CellError(code);
const isErr = (v: unknown): v is CellError => v instanceof CellError;

const NUMBER = /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i;

/** Value of a cell that is not a formula, as typed. */
export function literal(raw: string): Value {
  if (raw === '') return null;
  if (raw.startsWith("'")) return raw.slice(1);
  const trimmed = raw.trim();
  if (NUMBER.test(trimmed)) return Number(trimmed);
  if (/^(true|false)$/i.test(trimmed)) return trimmed.toLowerCase() === 'true';
  return raw;
}

export function display(v: Value): string {
  if (v === null) return '';
  if (typeof v === 'number') return formatNumber(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (isErr(v)) return v.code;
  return v;
}

/** A value as shown under a format code. */
export function formatValue(v: Value, code: string): string {
  if (typeof v === 'number') return formatNumeric(v, code);
  if (typeof v === 'string') return formatText(v, code);
  return display(v);
}

/** A value as written to CSV and tables: ISO dates, otherwise unrounded and unadorned. */
export function exportValue(v: Value, code: string): string {
  return (typeof v === 'number' && code ? isoFromSerial(v, code) : null) ?? display(v);
}

/** The wall clock of this machine as a serial number, for TODAY and NOW. */
function nowSerial(): number {
  const now = Date.now();
  const local = now - new Date(now).getTimezoneOffset() * 60_000;
  return serialFromYmd(1970, 1, 1) + local / DAY_MS;
}

function toNumber(v: Value): number | CellError {
  if (v === null) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (isErr(v)) return v;
  const trimmed = v.trim();
  if (NUMBER.test(trimmed)) return Number(trimmed);
  // Text that reads as a date counts as one in calculations, as in Excel.
  return parseDateInput(trimmed)?.serial ?? err('#VALUE!');
}

function toBool(v: Value): boolean | CellError {
  if (v === null) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (isErr(v)) return v;
  if (/^true$/i.test(v)) return true;
  if (/^false$/i.test(v)) return false;
  return err('#VALUE!');
}

const toText = (v: Value): string | CellError => (isErr(v) ? v : display(v));

/** Excel orders numbers < text < booleans; text compares case-insensitively. */
function compare(a: Value, b: Value): number {
  const rank = (v: Value): number => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === 'string') return a.toLowerCase().localeCompare((b as string).toLowerCase());
  return Number(a) - Number(b);
}

const astCache = new Map<string, Node | FormulaError>();

function parse(src: string): Node | FormulaError {
  let node = astCache.get(src);
  if (!node) {
    try {
      node = parseFormula(src);
    } catch (e) {
      if (!(e instanceof FormulaError)) throw e;
      node = e;
    }
    if (astCache.size > 50_000) astCache.clear();
    astCache.set(src, node);
  }
  return node;
}

/** Evaluates a workbook lazily; create a new one after every change. */
export class Calc {
  private readonly cache = new Map<string, Value>();
  private readonly visiting = new Set<string>();

  constructor(private readonly wb: Workbook) {}

  value(sheetIndex: number, row: number, col: number): Value {
    try {
      return this.cell(sheetIndex, row, col);
    } catch (e) {
      if (!(e instanceof RangeError)) throw e;
      // Long dependency chains overflow the stack: evaluate the sheet in reading order so each step is shallow.
      this.visiting.clear();
      this.warm(this.wb.sheets[sheetIndex]!, sheetIndex);
      return this.cell(sheetIndex, row, col);
    }
  }

  display(sheetIndex: number, row: number, col: number): string {
    return display(this.value(sheetIndex, row, col));
  }

  /** What the cell shows, with its number format applied. */
  shown(sheetIndex: number, row: number, col: number): string {
    const sheet = this.wb.sheets[sheetIndex]!;
    return formatValue(this.value(sheetIndex, row, col), getFormat(sheet, row, col));
  }

  private warm(sheet: Sheet, index: number): void {
    const formulas = Object.keys(sheet.cells)
      .filter((k) => sheet.cells[k]!.startsWith('='))
      .map(parseKey)
      .sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    for (const [r, c] of formulas) {
      try {
        this.cell(index, r, c);
      } catch (e) {
        if (!(e instanceof RangeError)) throw e;
        this.visiting.clear();
      }
    }
  }

  private cell(sheetIndex: number, row: number, col: number): Value {
    const sheet = this.wb.sheets[sheetIndex];
    if (!sheet) return err('#REF!');
    const raw = getRaw(sheet, row, col);
    if (!raw.startsWith('=')) return literal(raw);
    const id = `${sheetIndex}:${row},${col}`;
    const cached = this.cache.get(id);
    if (cached !== undefined) return cached;
    if (this.visiting.has(id)) return err('#CIRC!');
    this.visiting.add(id);
    let result: Value;
    try {
      const node = parse(raw.slice(1));
      result = node instanceof FormulaError ? err('#ERROR!') : this.scalar(this.evaluate(node, sheetIndex));
    } finally {
      this.visiting.delete(id);
    }
    // A formula that refers to nothing shows 0, as in Excel.
    if (result === null) result = 0;
    this.cache.set(id, result);
    return result;
  }

  private scalar(arg: Arg): Value {
    if (arg === null || typeof arg !== 'object' || isErr(arg)) return arg;
    const { range } = arg;
    // A single cell stands for its value; a larger range in a scalar position is an error.
    return range.length === 1 && range[0]!.length === 1 ? range[0]![0]! : err('#VALUE!');
  }

  private range(span: RefSpan, here: number): Arg {
    const index = span.sheet === null ? here : findSheet(this.wb, span.sheet);
    const sheet = this.wb.sheets[index];
    if (!sheet) return err('#REF!');
    const b = span.b ?? span.a;
    const top = Math.min(span.a.row, b.row);
    const left = Math.min(span.a.col, b.col);
    // Cells beyond the sheet are empty; do not walk them.
    const bottom = Math.min(Math.max(span.a.row, b.row), sheet.rows - 1);
    const right = Math.min(Math.max(span.a.col, b.col), sheet.cols - 1);
    const out: Value[][] = [];
    for (let r = top; r <= Math.max(bottom, top); r++) {
      const line: Value[] = [];
      for (let c = left; c <= Math.max(right, left); c++) line.push(this.cell(index, r, c));
      out.push(line);
    }
    return { range: out };
  }

  private evaluate(node: Node, here: number): Arg {
    switch (node.k) {
      case 'num':
      case 'str':
      case 'bool':
        return node.v;
      case 'err':
        return err(node.v);
      case 'ref':
        return this.range(node.ref, here);
      case 'unary': {
        const n = toNumber(this.scalar(this.evaluate(node.x, here)));
        return isErr(n) ? n : node.op === '-' ? -n : n;
      }
      case 'pct': {
        const n = toNumber(this.scalar(this.evaluate(node.x, here)));
        return isErr(n) ? n : n / 100;
      }
      case 'bin':
        return this.binary(node.op, this.scalar(this.evaluate(node.a, here)), this.scalar(this.evaluate(node.b, here)));
      case 'call':
        return this.call(node.name, node.args, here);
    }
  }

  private binary(op: string, a: Value, b: Value): Value {
    if (isErr(a)) return a;
    if (isErr(b)) return b;
    if (op === '&') return display(a) + display(b);
    if (['=', '<>', '<', '>', '<=', '>='].includes(op)) {
      const d = compare(a, b);
      return { '=': d === 0, '<>': d !== 0, '<': d < 0, '>': d > 0, '<=': d <= 0, '>=': d >= 0 }[op]!;
    }
    const x = toNumber(a);
    const y = toNumber(b);
    if (isErr(x)) return x;
    if (isErr(y)) return y;
    let r: number;
    switch (op) {
      case '+':
        r = x + y;
        break;
      case '-':
        r = x - y;
        break;
      case '*':
        r = x * y;
        break;
      case '/':
        if (y === 0) return err('#DIV/0!');
        r = x / y;
        break;
      default:
        r = x ** y;
    }
    return Number.isFinite(r) ? r : err('#NUM!');
  }

  /** Numbers for aggregate functions: ranges skip text and blanks, direct arguments are converted. */
  private numbers(args: Node[], here: number): number[] | CellError {
    const out: number[] = [];
    for (const node of args) {
      const arg = this.evaluate(node, here);
      if (arg !== null && typeof arg === 'object' && !isErr(arg)) {
        for (const line of arg.range) {
          for (const v of line) {
            if (isErr(v)) return v;
            if (typeof v === 'number') out.push(v);
          }
        }
      } else {
        const n = toNumber(arg);
        if (isErr(n)) return n;
        out.push(n);
      }
    }
    return out;
  }

  private values(args: Node[], here: number): Value[] {
    return args.flatMap((node) => {
      const arg = this.evaluate(node, here);
      return arg !== null && typeof arg === 'object' && !isErr(arg) ? arg.range.flat() : [arg];
    });
  }

  private call(name: string, args: Node[], here: number): Value {
    const arg = (i: number): Value => (args[i] ? this.scalar(this.evaluate(args[i], here)) : null);
    const aggregate = (fn: (ns: number[]) => Value): Value => {
      const ns = this.numbers(args, here);
      return isErr(ns) ? ns : fn(ns);
    };
    switch (name) {
      case 'SUM':
        return aggregate((ns) => ns.reduce((s, n) => s + n, 0));
      case 'AVERAGE':
        return aggregate((ns) => (ns.length ? ns.reduce((s, n) => s + n, 0) / ns.length : err('#DIV/0!')));
      case 'MIN':
        return aggregate((ns) => (ns.length ? Math.min(...ns) : 0));
      case 'MAX':
        return aggregate((ns) => (ns.length ? Math.max(...ns) : 0));
      case 'COUNT':
        return this.values(args, here).filter((v) => typeof v === 'number').length;
      case 'COUNTA':
        return this.values(args, here).filter((v) => v !== null && v !== '').length;
      case 'IF': {
        if (args.length < 2 || args.length > 3) return err('#VALUE!');
        const cond = toBool(arg(0));
        if (isErr(cond)) return cond;
        return cond ? arg(1) : args.length > 2 ? arg(2) : false;
      }
      case 'IFERROR': {
        const v = arg(0);
        return isErr(v) ? arg(1) : v;
      }
      case 'AND':
      case 'OR': {
        const bools: boolean[] = [];
        for (const v of this.values(args, here)) {
          if (v === null || typeof v === 'string') continue;
          const b = toBool(v);
          if (isErr(b)) return b;
          bools.push(b);
        }
        if (!bools.length) return err('#VALUE!');
        return name === 'AND' ? bools.every(Boolean) : bools.some(Boolean);
      }
      case 'NOT': {
        const b = toBool(arg(0));
        return isErr(b) ? b : !b;
      }
      case 'ABS': {
        const n = toNumber(arg(0));
        return isErr(n) ? n : Math.abs(n);
      }
      case 'ROUND': {
        const n = toNumber(arg(0));
        const digits = toNumber(arg(1));
        if (isErr(n)) return n;
        if (isErr(digits)) return digits;
        // Half away from zero; trimming to 15 digits first keeps 1.005 from rounding down.
        const scale = 10 ** Math.trunc(digits);
        const r = (Math.sign(n) * Math.round(Number((Math.abs(n) * scale).toPrecision(15)))) / scale;
        return Number.isFinite(r) ? r : err('#NUM!');
      }
      case 'CONCAT':
      case 'CONCATENATE': {
        let s = '';
        for (const v of this.values(args, here)) {
          const text = toText(v);
          if (isErr(text)) return text;
          s += text;
        }
        return s;
      }
      case 'LEN': {
        const text = toText(arg(0));
        return isErr(text) ? text : [...text].length;
      }
      case 'TODAY':
        return args.length ? err('#VALUE!') : Math.floor(nowSerial());
      case 'NOW':
        return args.length ? err('#VALUE!') : nowSerial();
      case 'DATE': {
        if (args.length !== 3) return err('#VALUE!');
        const parts: number[] = [];
        for (let i = 0; i < 3; i++) {
          const n = toNumber(arg(i));
          if (isErr(n)) return n;
          parts.push(Math.floor(n));
        }
        let [year, month, day] = parts as [number, number, number];
        // As in Excel, years below 1900 count from 1900.
        if (year >= 0 && year < 1900) year += 1900;
        if (year < 1900 || year > 9999 || Math.abs(month) > 120_000 || Math.abs(day) > MAX_SERIAL) return err('#NUM!');
        const serial = serialFromYmd(year, month, day);
        return serial >= 0 && serial <= MAX_SERIAL ? serial : err('#NUM!');
      }
      case 'YEAR':
      case 'MONTH':
      case 'DAY': {
        const n = toNumber(arg(0));
        if (isErr(n)) return n;
        if (n < 0 || n >= MAX_SERIAL + 1) return err('#NUM!');
        const d = partsFromSerial(Math.floor(n));
        return name === 'YEAR' ? d.year : name === 'MONTH' ? d.month : d.day;
      }
      case 'TEXT': {
        if (args.length !== 2) return err('#VALUE!');
        let v = arg(0) ?? 0;
        const code = toText(arg(1));
        if (isErr(code)) return code;
        if (isErr(v)) return v;
        if (code === '') return '';
        if (typeof v === 'string' && v.trim() !== '') {
          const n = toNumber(v);
          if (!isErr(n)) v = n;
        }
        return formatValue(v, code);
      }
      default:
        return err('#NAME?');
    }
  }
}
