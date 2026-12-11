/** Lookup, conditional aggregate, statistical, text and date functions, as in Excel. */
import { MAX_SERIAL, parseDateInput, partsFromSerial, serialFromYmd } from './date';
import type { Node } from './formula';
import { parseNumberInput } from './numinput';
import {
  CellError,
  NUMBER,
  compare,
  display,
  err,
  errorNamed,
  isErr,
  toBool,
  toNumber,
  type Arg,
  type Value,
} from './values';

export interface Context {
  evaluate(node: Node): Arg;
  /** The i-th argument as a single value. */
  value(i: number): Value;
  numbers(nodes: Node[]): number[] | CellError;
}

/** Longest text a cell can hold. */
const MAX_TEXT = 32_767;

/** Thrown to end a function with an error value. */
class Stop {
  constructor(readonly error: CellError) {}
}
const stop = (code: string): never => {
  throw new Stop(err(code));
};
const unwrap = <T>(v: T | CellError): T => {
  if (isErr(v)) throw new Stop(v);
  return v as T;
};

/** A range with the size it was written with; cells beyond the sheet are empty. */
interface Area {
  rows: number;
  cols: number;
  /** The cells within the sheet. */
  values: Value[][];
}

type Criterion = (v: Value) => boolean;
type Pair = [Area, Criterion];

const at = (a: Area, r: number, c: number): Value => a.values[r]?.[c] ?? null;
const asRange = (v: Value): Arg => ({ range: [[v]] });

/** A block within an area, no larger than the part of it that is on the sheet. */
const part = (a: Area, top: number, left: number, rows: number, cols: number): Arg => ({
  range: Array.from({ length: Math.min(rows, Math.max(1, a.values.length)) }, (_, r) =>
    Array.from({ length: Math.min(cols, Math.max(1, a.values[0]?.length ?? 1)) }, (_, c) => at(a, top + r, left + c)),
  ),
});

function area(node: Node | undefined, ctx: Context): Area {
  if (!node) return stop('#VALUE!');
  const arg = ctx.evaluate(node);
  if (isErr(arg)) throw new Stop(arg);
  if (arg === null || typeof arg !== 'object') return stop('#VALUE!');
  const { range } = arg as { range: Value[][] };
  if (node.k !== 'ref') return { rows: range.length, cols: range[0]?.length ?? 0, values: range };
  const { a, b } = node.ref;
  const end = b ?? a;
  return { rows: Math.abs(end.row - a.row) + 1, cols: Math.abs(end.col - a.col) + 1, values: range };
}

/** A one-row or one-column area as a list. */
function vector(a: Area, code: string): { length: number; values: Value[]; down: boolean } {
  if (a.rows > 1 && a.cols > 1) return stop(code);
  const down = a.cols === 1;
  return { down, length: down ? a.rows : a.cols, values: down ? a.values.map((r) => r[0]!) : a.values[0]! };
}

// --- criteria and wildcards ---

/** `*`, `?` and `~` escapes as a regular expression source. */
function wildcard(pattern: string): string {
  let out = '';
  for (let i = 0; i < pattern.length; i++) {
    let ch = pattern[i]!;
    if (ch === '~' && '*?~'.includes(pattern[i + 1] ?? ' ')) ch = pattern[++i]!;
    else if (ch === '*' || ch === '?') {
      out += ch === '*' ? '[\\s\\S]*' : '[\\s\\S]';
      continue;
    }
    out += ch.replace(/[.*+?^${}()|[\]\\]/, '\\$&');
  }
  return out;
}

/** The number a text stands for (`12`, `1,200`, `50%`, `2026/12/1`), or `null`. */
function numberIn(text: string): number | null {
  const t = text.trim();
  if (NUMBER.test(t)) return Number(t);
  const typed = parseNumberInput(t);
  if (typed) return Number(typed.value);
  return parseDateInput(t)?.serial ?? null;
}

const ordered = (op: string, d: number): boolean =>
  op === '<' ? d < 0 : op === '>' ? d > 0 : op === '<=' ? d <= 0 : d >= 0;

/** The test a COUNTIF-style criterion stands for. */
function criterion(raw: Value): Criterion {
  // A reference to an empty cell counts as 0.
  const given = raw ?? 0;
  let op = '=';
  let operand: Value = given;
  if (typeof given === 'string') {
    const m = /^(<>|<=|>=|<|>|=)?([\s\S]*)$/.exec(given)!;
    op = m[1] ?? '=';
    const text = m[2]!;
    if (text === '') {
      // `""` matches empty cells and empty text, `"="` only empty cells, `"<>"` everything filled.
      if (!m[1]) return (v) => v === null || v === '';
      if (op === '=') return (v) => v === null;
      return op === '<>' ? (v) => v !== null : () => false;
    }
    const n = numberIn(text);
    if (n !== null) operand = n;
    else if (/^(true|false)$/i.test(text)) operand = text.toLowerCase() === 'true';
    else operand = errorNamed(text) ?? text;
  }

  let equals: Criterion;
  let order: (v: Value) => number | null;
  if (typeof operand === 'number') {
    const x = operand;
    const read = (v: Value): number | null => (typeof v === 'number' ? v : typeof v === 'string' ? numberIn(v) : null);
    equals = (v) => read(v) === x;
    order = (v) => {
      const y = read(v);
      return y === null ? null : y - x;
    };
  } else if (typeof operand === 'string') {
    const text = operand;
    const re = new RegExp(`^${wildcard(text)}$`, 'i');
    equals = (v) => typeof v === 'string' && re.test(v);
    order = (v) => (typeof v === 'string' && v !== '' ? compare(v, text) : null);
  } else if (typeof operand === 'boolean') {
    const x = operand;
    equals = (v) => v === x;
    order = (v) => (typeof v === 'boolean' ? Number(v) - Number(x) : null);
  } else {
    const code = (operand as CellError).code;
    equals = (v) => isErr(v) && v.code === code;
    order = () => null;
  }

  if (op === '=') return equals;
  if (op === '<>') return (v) => !equals(v);
  return (v) => {
    const d = order(v);
    return d !== null && ordered(op, d);
  };
}

/** Calls `hit` for each matching position within the sheet; returns the number of matches in the whole area. */
function matching(pairs: Pair[], hit: (r: number, c: number) => void): number {
  const { rows, cols } = pairs[0]![0];
  if (pairs.some(([a]) => a.rows !== rows || a.cols !== cols)) return stop('#VALUE!');
  const height = Math.min(rows, Math.max(...pairs.map(([a]) => a.values.length)));
  const width = Math.min(cols, Math.max(...pairs.map(([a]) => a.values[0]?.length ?? 0)));
  let count = 0;
  for (let r = 0; r < height; r++) {
    for (let c = 0; c < width; c++) {
      if (!pairs.every(([a, test]) => test(at(a, r, c)))) continue;
      count++;
      hit(r, c);
    }
  }
  // Everything beyond is empty.
  if (pairs.every(([, test]) => test(null))) count += rows * cols - height * width;
  return count;
}

function conditional(kind: 'count' | 'sum' | 'average', pairs: Pair[], target: Area | null): number {
  let sum = 0;
  let n = 0;
  if (target && (target.rows !== pairs[0]![0].rows || target.cols !== pairs[0]![0].cols)) return stop('#VALUE!');
  const count = matching(pairs, (r, c) => {
    if (!target) return;
    const v = unwrap<Value>(at(target, r, c));
    if (typeof v !== 'number') return;
    sum += v;
    n++;
  });
  if (kind === 'count') return count;
  if (kind === 'sum') return sum;
  return n ? sum / n : stop('#DIV/0!');
}

function pairsFrom(args: Node[], from: number, ctx: Context): Pair[] {
  if ((args.length - from) % 2) return stop('#VALUE!');
  const pairs: Pair[] = [];
  for (let i = from; i < args.length; i += 2) pairs.push([area(args[i], ctx), criterion(ctx.value(i + 1))]);
  return pairs;
}

/** SUMIF's third argument takes its top-left corner from the reference and its size from the criteria range. */
function resized(node: Node, rows: number, cols: number): Node {
  if (node.k !== 'ref') return node;
  const { a, b, sheet } = node.ref;
  const top = { ...a, row: Math.min(a.row, (b ?? a).row), col: Math.min(a.col, (b ?? a).col) };
  return { k: 'ref', ref: { sheet, a: top, b: { ...top, row: top.row + rows - 1, col: top.col + cols - 1 } } };
}

// --- lookup ---

const sameType = (a: Value, b: Value): boolean => a !== null && typeof a === typeof b;

function exactIndex(list: Value[], wanted: Value, wildcards: boolean): number {
  if (typeof wanted === 'string' && wildcards) {
    const re = new RegExp(`^${wildcard(wanted)}$`, 'i');
    return list.findIndex((v) => typeof v === 'string' && re.test(v));
  }
  return list.findIndex((v) => sameType(v, wanted) && compare(v, wanted) === 0);
}

/** In a sorted list, the last entry not past `wanted` (`direction` -1 for descending order). */
function nearestIndex(list: Value[], wanted: Value, direction: 1 | -1): number {
  let found = -1;
  for (let i = 0; i < list.length; i++) {
    const v = list[i]!;
    if (!sameType(v, wanted)) continue;
    if (compare(v, wanted) * direction > 0) break;
    found = i;
  }
  return found;
}

// --- helpers of the functions ---

type Run = (args: Node[], ctx: Context) => Arg;

const num = (ctx: Context, i: number): number => unwrap<number>(toNumber(ctx.value(i)));
const int = (ctx: Context, i: number): number => Math.trunc(num(ctx, i));
const str = (ctx: Context, i: number): string => display(unwrap<Value>(ctx.value(i)));
const bool = (ctx: Context, i: number): boolean => unwrap<boolean>(toBool(ctx.value(i)));
const given = (args: Node[], i: number): boolean => {
  const node = args[i];
  return !!node && !(node.k === 'str' && node.omitted);
};
const finite = (n: number): number => (Number.isFinite(n) ? n : stop('#NUM!'));
const trim15 = (n: number): number => Number(n.toPrecision(15));

const single = (kind: 'sum' | 'average'): Run => (args, ctx) => {
  const range = area(args[0], ctx);
  const test = criterion(ctx.value(1));
  const target = given(args, 2) ? area(resized(args[2]!, range.rows, range.cols), ctx) : range;
  return conditional(kind, [[range, test]], target);
};

const statistic = (fn: (ns: number[]) => number): Run => (args, ctx) =>
  finite(fn(unwrap<number[]>(ctx.numbers(args))));

const variance = (ns: number[], sample: boolean): number => {
  if (ns.length < (sample ? 2 : 1)) return stop('#DIV/0!');
  const mean = ns.reduce((s, n) => s + n, 0) / ns.length;
  return ns.reduce((s, n) => s + (n - mean) ** 2, 0) / (ns.length - (sample ? 1 : 0));
};
const deviation = (sample: boolean): Run => statistic((ns) => Math.sqrt(variance(ns, sample)));
const spread = (sample: boolean): Run => statistic((ns) => variance(ns, sample));

const median = statistic((ns) => {
  if (!ns.length) return stop('#NUM!');
  const sorted = [...ns].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2;
});

const sumProduct: Run = (args, ctx) => {
  const areas = args.map((node): Area => {
    const arg = ctx.evaluate(node);
    if (arg !== null && typeof arg === 'object' && !isErr(arg)) return area(node, ctx);
    return { rows: 1, cols: 1, values: [[unwrap<Value>(arg as Value)]] };
  });
  const first = areas[0]!;
  if (areas.some((a) => a.rows !== first.rows || a.cols !== first.cols)) return stop('#VALUE!');
  let sum = 0;
  // Cells beyond the first area's sheet are empty there, so their products are 0.
  for (let r = 0; r < first.values.length; r++) {
    for (let c = 0; c < first.values[r]!.length; c++) {
      let product = 1;
      for (const a of areas) {
        const v = unwrap<Value>(at(a, r, c));
        product *= typeof v === 'number' ? v : 0;
      }
      sum += product;
    }
  }
  return finite(sum);
};

const rounding = (round: (x: number) => number): Run => (_, ctx) => {
  const n = num(ctx, 0);
  const scale = 10 ** int(ctx, 1);
  return finite((Math.sign(n) * round(trim15(Math.abs(n) * scale))) / scale);
};

const table = (horizontal: boolean): Run => (args, ctx) => {
  const wanted = unwrap<Value>(ctx.value(0));
  const a = area(args[1], ctx);
  const index = int(ctx, 2);
  const approximate = args.length > 3 ? bool(ctx, 3) : true;
  if (index < 1) return stop('#VALUE!');
  if (index > (horizontal ? a.rows : a.cols)) return stop('#REF!');
  const keys = horizontal ? (a.values[0] ?? []) : a.values.map((r) => r[0]!);
  const i = approximate ? nearestIndex(keys, wanted, 1) : exactIndex(keys, wanted, true);
  if (i < 0) return stop('#N/A');
  return asRange(horizontal ? at(a, index - 1, i) : at(a, i, index - 1));
};

const indexOf: Run = (args, ctx) => {
  const a = area(args[0], ctx);
  let row = int(ctx, 1);
  let col = args.length > 2 ? int(ctx, 2) : 0;
  // A single row takes its one index as the column.
  if (args.length === 2 && a.rows === 1) [row, col] = [1, row];
  else if (args.length === 2 && a.cols === 1) col = 1;
  if (row < 0 || col < 0) return stop('#VALUE!');
  if (row > a.rows || col > a.cols) return stop('#REF!');
  // 0 stands for the whole row or column.
  return part(a, row ? row - 1 : 0, col ? col - 1 : 0, row ? 1 : a.rows, col ? 1 : a.cols);
};

const match: Run = (args, ctx) => {
  const wanted = unwrap<Value>(ctx.value(0));
  const list = vector(area(args[1], ctx), '#N/A').values;
  const type = args.length > 2 ? num(ctx, 2) : 1;
  const i = type === 0 ? exactIndex(list, wanted, true) : nearestIndex(list, wanted, type > 0 ? 1 : -1);
  return i < 0 ? stop('#N/A') : i + 1;
};

const xlookup: Run = (args, ctx) => {
  const wanted = unwrap<Value>(ctx.value(0));
  const keys = vector(area(args[1], ctx), '#VALUE!');
  const result = area(args[2], ctx);
  if ((keys.down ? result.rows : result.cols) !== keys.length) return stop('#VALUE!');
  const i = exactIndex(keys.values, wanted, false);
  if (i < 0) return given(args, 3) ? ctx.evaluate(args[3]!) : stop('#N/A');
  return keys.down ? part(result, i, 0, 1, result.cols) : part(result, 0, i, result.rows, 1);
};

/** The text position of FIND and SEARCH, 1-based and counted in characters. */
const position = (search: boolean): Run => (args, ctx) => {
  const needle = str(ctx, 0);
  const chars = [...str(ctx, 1)];
  const start = args.length > 2 ? int(ctx, 2) : 1;
  if (start < 1 || start > Math.max(1, chars.length)) return stop('#VALUE!');
  const rest = chars.slice(start - 1).join('');
  const found = search ? rest.search(new RegExp(wildcard(needle), 'i')) : rest.indexOf(needle);
  return found < 0 ? stop('#VALUE!') : start + [...rest.slice(0, found)].length;
};

const substitute: Run = (args, ctx) => {
  const source = str(ctx, 0);
  const old = str(ctx, 1);
  const next = str(ctx, 2);
  const nth = args.length > 3 ? int(ctx, 3) : null;
  if (nth !== null && nth < 1) return stop('#VALUE!');
  if (old === '') return source;
  const pieces = source.split(old);
  const out =
    nth === null ? pieces.join(next) : pieces.reduce((s, piece, i) => s + (i === nth ? next : old) + piece);
  return out.length > MAX_TEXT ? stop('#VALUE!') : out;
};

const textJoin: Run = (args, ctx) => {
  const delimiter = str(ctx, 0);
  const skipEmpty = bool(ctx, 1);
  const items: string[] = [];
  for (const node of args.slice(2)) {
    const arg = ctx.evaluate(node);
    const isRange = arg !== null && typeof arg === 'object' && !isErr(arg);
    const list = isRange ? (arg as { range: Value[][] }).range.flat() : [arg as Value];
    for (const v of list) {
      const s = display(unwrap<Value>(v));
      if (s !== '' || !skipEmpty) items.push(s);
    }
  }
  const out = items.join(delimiter);
  return out.length > MAX_TEXT ? stop('#VALUE!') : out;
};

/** A date argument as a serial number in Excel's range. */
const serial = (ctx: Context, i: number): number => {
  const n = num(ctx, i);
  return n >= 0 && n < MAX_SERIAL + 1 ? n : stop('#NUM!');
};

/** The same day (or the last day) of the month `months` later. */
const monthShift = (end: boolean): Run => (_, ctx) => {
  const d = partsFromSerial(Math.floor(serial(ctx, 0)));
  const months = int(ctx, 1);
  if (Math.abs(months) > 120_000) return stop('#NUM!');
  const last = serialFromYmd(d.year, d.month + months + 1, 0);
  const result = end ? last : Math.min(serialFromYmd(d.year, d.month + months, d.day), last);
  return result >= 0 && result <= MAX_SERIAL ? result : stop('#NUM!');
};

const clockPart = (field: 'hour' | 'minute' | 'second'): Run => (_, ctx) => partsFromSerial(serial(ctx, 0))[field];

const weekDay: Run = (args, ctx) => {
  const { weekday } = partsFromSerial(Math.floor(serial(ctx, 0)));
  const type = given(args, 1) ? int(ctx, 1) : 1;
  if (type === 1) return weekday + 1;
  return type === 2 ? ((weekday + 6) % 7) + 1 : stop('#NUM!');
};

const datedif: Run = (_, ctx) => {
  const from = Math.floor(serial(ctx, 0));
  const to = Math.floor(serial(ctx, 1));
  const unit = str(ctx, 2).toUpperCase();
  if (from > to) return stop('#NUM!');
  if (unit === 'D') return to - from;
  const a = partsFromSerial(from);
  const b = partsFromSerial(to);
  const months = (b.year - a.year) * 12 + (b.month - a.month) - (b.day < a.day ? 1 : 0);
  return unit === 'M' ? months : unit === 'Y' ? Math.floor(months / 12) : stop('#NUM!');
};

const text = (fn: (s: string) => string): Run => (_, ctx) => fn(str(ctx, 0));

// --- the functions ---

const MANY = 255;

/** Name to [fewest arguments, most arguments, implementation]. */
const LIBRARY: Record<string, [number, number, Run]> = {
  COUNTIF: [2, 2, (args, ctx) => conditional('count', pairsFrom(args, 0, ctx), null)],
  COUNTIFS: [2, MANY, (args, ctx) => conditional('count', pairsFrom(args, 0, ctx), null)],
  SUMIF: [2, 3, single('sum')],
  AVERAGEIF: [2, 3, single('average')],
  SUMIFS: [3, MANY, (args, ctx) => conditional('sum', pairsFrom(args, 1, ctx), area(args[0], ctx))],
  AVERAGEIFS: [3, MANY, (args, ctx) => conditional('average', pairsFrom(args, 1, ctx), area(args[0], ctx))],
  COUNTBLANK: [1, 1, (args, ctx) => conditional('count', [[area(args[0], ctx), (v) => v === null || v === '']], null)],

  MEDIAN: [1, MANY, median],
  STDEV: [1, MANY, deviation(true)],
  'STDEV.S': [1, MANY, deviation(true)],
  'STDEV.P': [1, MANY, deviation(false)],
  VAR: [1, MANY, spread(true)],
  'VAR.S': [1, MANY, spread(true)],
  'VAR.P': [1, MANY, spread(false)],
  PRODUCT: [1, MANY, statistic((ns) => (ns.length ? ns.reduce((p, n) => p * n, 1) : 0))],
  SUMPRODUCT: [1, MANY, sumProduct],
  ROUNDUP: [2, 2, rounding(Math.ceil)],
  ROUNDDOWN: [2, 2, rounding(Math.floor)],
  INT: [1, 1, (_, ctx) => Math.floor(trim15(num(ctx, 0)))],
  MOD: [2, 2, (_, ctx) => {
    const n = num(ctx, 0);
    const d = num(ctx, 1);
    if (d === 0) return stop('#DIV/0!');
    return finite(trim15(n - d * Math.floor(trim15(n / d))));
  }],
  SQRT: [1, 1, (_, ctx) => finite(Math.sqrt(num(ctx, 0)))],
  POWER: [2, 2, (_, ctx) => {
    const base = num(ctx, 0);
    const exponent = num(ctx, 1);
    if (base === 0 && exponent <= 0) return stop(exponent ? '#DIV/0!' : '#NUM!');
    return finite(base ** exponent);
  }],

  VLOOKUP: [3, 4, table(false)],
  HLOOKUP: [3, 4, table(true)],
  INDEX: [2, 3, indexOf],
  MATCH: [2, 3, match],
  XLOOKUP: [3, 4, xlookup],

  LEFT: [1, 2, (args, ctx) => {
    const n = args.length > 1 ? int(ctx, 1) : 1;
    return n < 0 ? stop('#VALUE!') : [...str(ctx, 0)].slice(0, n).join('');
  }],
  RIGHT: [1, 2, (args, ctx) => {
    const n = args.length > 1 ? int(ctx, 1) : 1;
    const chars = [...str(ctx, 0)];
    return n < 0 ? stop('#VALUE!') : chars.slice(Math.max(0, chars.length - n)).join('');
  }],
  MID: [3, 3, (_, ctx) => {
    const start = int(ctx, 1);
    const n = int(ctx, 2);
    return start < 1 || n < 0 ? stop('#VALUE!') : [...str(ctx, 0)].slice(start - 1, start - 1 + n).join('');
  }],
  TRIM: [1, 1, text((s) => s.replace(/ +/g, ' ').replace(/^ | $/g, ''))],
  UPPER: [1, 1, text((s) => s.toUpperCase())],
  LOWER: [1, 1, text((s) => s.toLowerCase())],
  SUBSTITUTE: [3, 4, substitute],
  FIND: [2, 3, position(false)],
  SEARCH: [2, 3, position(true)],
  VALUE: [1, 1, (_, ctx) => {
    const v = unwrap<Value>(ctx.value(0));
    if (v === null) return 0;
    if (typeof v === 'number') return v;
    return (typeof v === 'string' ? numberIn(v) : null) ?? stop('#VALUE!');
  }],
  TEXTJOIN: [3, MANY, textJoin],
  REPT: [2, 2, (_, ctx) => {
    const s = str(ctx, 0);
    const n = int(ctx, 1);
    if (n < 0 || s.length * n > MAX_TEXT) return stop('#VALUE!');
    return s ? s.repeat(n) : '';
  }],

  ISBLANK: [1, 1, (_, ctx) => ctx.value(0) === null],
  ISNUMBER: [1, 1, (_, ctx) => typeof ctx.value(0) === 'number'],
  ISTEXT: [1, 1, (_, ctx) => typeof ctx.value(0) === 'string'],
  ISERROR: [1, 1, (_, ctx) => isErr(ctx.value(0))],
  IFS: [2, MANY, (args, ctx) => {
    if (args.length % 2) return stop('#VALUE!');
    for (let i = 0; i < args.length; i += 2) if (bool(ctx, i)) return ctx.value(i + 1);
    return stop('#N/A');
  }],
  IFNA: [2, 2, (_, ctx) => {
    const v = ctx.value(0);
    return isErr(v) && v.code === '#N/A' ? ctx.value(1) : v;
  }],

  EDATE: [2, 2, monthShift(false)],
  EOMONTH: [2, 2, monthShift(true)],
  WEEKDAY: [1, 2, weekDay],
  HOUR: [1, 1, clockPart('hour')],
  MINUTE: [1, 1, clockPart('minute')],
  SECOND: [1, 1, clockPart('second')],
  DATEDIF: [3, 3, datedif],
};

/** The result of a function, or `undefined` when there is none of that name. */
export function callLibrary(name: string, args: Node[], ctx: Context): Arg | undefined {
  if (!Object.hasOwn(LIBRARY, name)) return undefined;
  const [min, max, run] = LIBRARY[name]!;
  if (args.length < min || args.length > max) return err('#VALUE!');
  try {
    return run(args, ctx);
  } catch (e) {
    if (e instanceof Stop) return e.error;
    throw e;
  }
}
