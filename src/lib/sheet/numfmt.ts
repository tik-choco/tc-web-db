/**
 * Excel number format codes: what a value looks like. Formats never change the
 * value itself. Codes using features not handled here fall back to the plain look.
 */
import { DAY_MS, MAX_SERIAL, partsFromSerial } from './date';

export const TEXT_FORMAT = '@';

/** Up to 15 significant digits, so 0.1 + 0.2 shows as 0.3. */
export const formatNumber = (n: number): string => {
  if (!Number.isFinite(n)) return '#NUM!';
  if (Object.is(n, -0)) return '0';
  return String(Number(n.toPrecision(15)));
};

const isGeneral = (code: string): boolean => code === '' || /^general$/i.test(code);

type Token =
  | { t: 'lit'; v: string }
  /** A character that means something in a format code. */
  | { t: 'ch'; v: string; at: number }
  | { t: 'elapsed'; v: string };

interface Section {
  tokens: Token[];
  /** Position of the section within the code. */
  from: number;
  to: number;
}

/** Splits a code at `;` and separates quoted and escaped text from format characters. */
function sections(code: string): Section[] {
  const out: Section[] = [{ tokens: [], from: 0, to: code.length }];
  let tokens = out[0]!.tokens;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]!;
    if (ch === '"') {
      const end = code.indexOf('"', i + 1);
      const stop = end < 0 ? code.length : end;
      tokens.push({ t: 'lit', v: code.slice(i + 1, stop) });
      i = stop;
    } else if (ch === '\\') {
      tokens.push({ t: 'lit', v: code[++i] ?? '' });
    } else if (ch === '_') {
      tokens.push({ t: 'lit', v: ' ' });
      i++;
    } else if (ch === '*') {
      i++;
    } else if (ch === '[') {
      const end = code.indexOf(']', i + 1);
      const stop = end < 0 ? code.length : end;
      const inner = code.slice(i + 1, stop);
      if (/^(h+|m+|s+)$/i.test(inner)) tokens.push({ t: 'elapsed', v: inner.toLowerCase() });
      // `[$¥-411]` carries a currency sign; colors, conditions and locales are ignored.
      else if (inner.startsWith('$')) tokens.push({ t: 'lit', v: inner.slice(1).split('-')[0]! });
      i = stop;
    } else if (ch === ';') {
      out[out.length - 1]!.to = i;
      out.push({ tokens: [], from: i + 1, to: code.length });
      tokens = out[out.length - 1]!.tokens;
    } else if (/^general/i.test(code.slice(i, i + 7))) {
      tokens.push({ t: 'ch', v: 'General', at: i });
      i += 6;
    } else {
      tokens.push({ t: 'ch', v: ch, at: i });
    }
  }
  return out;
}

const isDateSection = (s: Section): boolean =>
  s.tokens.some((tok) => tok.t === 'elapsed' || (tok.t === 'ch' && /^[ymdhs]$/i.test(tok.v)));

export const isDateFormat = (code: string): boolean => !isGeneral(code) && isDateSection(sections(code)[0]!);

/** Whether a code shows numbers as percentages; a quoted `%` does not count. */
export function isPercentFormat(code: string): boolean {
  if (isGeneral(code) || isDateFormat(code)) return false;
  return sections(code)[0]!.tokens.some((tok) => tok.t === 'ch' && tok.v === '%');
}

/** Whether a code shows a calendar date (not only a time of day or a duration). */
export function hasDatePart(code: string): boolean {
  if (!isDateFormat(code)) return false;
  const chars = sections(code)[0]!
    .tokens.map((tok) => (tok.t === 'ch' ? tok.v.toLowerCase() : tok.t === 'elapsed' ? 'h' : ' '))
    .join('');
  // A lone `m` next to hours or seconds means minutes.
  return /[yd]/.test(chars) || (chars.includes('m') && !/[hs]/.test(chars));
}

// --- dates ---

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const ERAS: [number, string, string, string][] = [
  [20190501, 'R', '令', '令和'],
  [19890108, 'H', '平', '平成'],
  [19261225, 'S', '昭', '昭和'],
  [19120730, 'T', '大', '大正'],
  [0, 'M', '明', '明治'],
];
const ERA_START_YEAR: Record<string, number> = { R: 2019, H: 1989, S: 1926, T: 1912, M: 1868 };

const pad = (n: number, width: number): string => String(n).padStart(width, '0');

type DatePiece = { k: string; n: number } | { text: string };

function datePieces(tokens: Token[]): DatePiece[] {
  const out: DatePiece[] = [];
  const chars = tokens.map((tok) => (tok.t === 'ch' ? tok.v : ''));
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i]!;
    if (tok.t === 'lit') {
      out.push({ text: tok.v });
      continue;
    }
    if (tok.t === 'elapsed') {
      out.push({ k: `[${tok.v[0]}]`, n: tok.v.length });
      continue;
    }
    const rest = chars.slice(i, i + 5).join('');
    const half = /^(am\/pm|a\/p)/i.exec(rest);
    if (half) {
      out.push({ k: 'ampm', n: half[0].length });
      i += half[0].length - 1;
      continue;
    }
    const k = tok.v.toLowerCase();
    let n = 1;
    if (/^[ymdhsgea]$/.test(k)) {
      while (chars[i + n]?.toLowerCase() === k) n++;
      i += n - 1;
      out.push({ k, n });
    } else if (k === '.' && chars[i + 1] === '0') {
      while (chars[i + 1 + n] === '0') n++;
      out.push({ k: '.', n: Math.min(3, n) });
      i += n;
    } else {
      out.push({ text: tok.v });
    }
  }
  // `m` is a minute after hours or before seconds, a month otherwise.
  const fields = out.filter((p): p is { k: string; n: number } => 'k' in p && p.k !== 'ampm' && p.k !== '.');
  fields.forEach((p, i) => {
    if (p.k === 'm' && p.n <= 2 && (/^\[?h/.test(fields[i - 1]?.k ?? '') || /^\[?s/.test(fields[i + 1]?.k ?? ''))) {
      p.k = 'min';
    }
  });
  return out;
}

function formatDate(tokens: Token[], serial: number): string {
  const pieces = datePieces(tokens);
  const digits = pieces.reduce((max, p) => ('k' in p && p.k === '.' ? Math.max(max, p.n) : max), 0);
  const unit = 10 ** (3 - digits);
  const total = Math.round(Math.round(serial * DAY_MS) / unit) * unit;
  const d = partsFromSerial(total / DAY_MS);
  const twelve = pieces.some((p) => 'k' in p && p.k === 'ampm');
  const ymd = d.year * 10_000 + d.month * 100 + d.day;
  const [, eraLetter, eraShort, eraLong] = ERAS.find(([start]) => ymd >= start)!;
  const eraYear = d.year - ERA_START_YEAR[eraLetter]! + 1;

  return pieces
    .map((p) => {
      if ('text' in p) return p.text;
      const { k, n } = p;
      switch (k) {
        case 'y':
          return n > 2 ? pad(d.year, 4) : pad(d.year % 100, 2);
        case 'e':
          return pad(eraYear, n);
        case 'g':
          return n === 1 ? eraLetter : n === 2 ? eraShort : eraLong;
        case 'm':
          if (n <= 2) return pad(d.month, n);
          return n === 3 ? MONTHS[d.month - 1]!.slice(0, 3) : n === 4 ? MONTHS[d.month - 1]! : MONTHS[d.month - 1]![0]!;
        case 'd':
          if (n <= 2) return pad(d.day, n);
          return n === 3 ? DAYS[d.weekday]!.slice(0, 3) : DAYS[d.weekday]!;
        case 'a':
          // Japanese weekday: aaa is 金, aaaa is 金曜日.
          if (n < 3) return 'a'.repeat(n);
          return '日月火水木金土'[d.weekday]! + (n > 3 ? '曜日' : '');
        case 'h':
          return pad(twelve ? d.hour % 12 || 12 : d.hour, Math.min(n, 2));
        case 'min':
          return pad(d.minute, n);
        case 's':
          return pad(d.second, Math.min(n, 2));
        case '.':
          return `.${pad(d.ms, 3).slice(0, n)}`;
        case 'ampm':
          return n === 5 ? (d.hour < 12 ? 'AM' : 'PM') : d.hour < 12 ? 'A' : 'P';
        case '[h]':
          return pad(Math.floor(total / 3_600_000), n);
        case '[m]':
          return pad(Math.floor(total / 60_000), n);
        case '[s]':
          return pad(Math.floor(total / 1000), n);
        default:
          return '';
      }
    })
    .join('');
}

// --- numbers ---

/** Half away from zero; trimming to 15 digits first keeps 1.005 from rounding down. */
function fixed(x: number, decimals: number): string {
  const scale = 10 ** decimals;
  const scaled = Math.round(Number((x * scale).toPrecision(15)));
  return (Number.isSafeInteger(scaled) ? scaled / scale : x).toFixed(decimals);
}

const isDigit = (tok: Token | undefined): boolean => tok?.t === 'ch' && /^[0#?]$/.test(tok.v);

/** A positive number laid out in the placeholders of a section. `null` when not supported. */
function layoutNumber(tokens: Token[], value: number): { text: string; zero: boolean } | null {
  const first = tokens.findIndex(isDigit);
  if (tokens.some((tok) => tok.t === 'ch' && tok.v === 'General')) {
    const text = tokens.map((tok) => (tok.t === 'ch' && tok.v === 'General' ? formatNumber(value) : tok.v)).join('');
    return { text, zero: value === 0 };
  }
  if (first < 0) return { text: tokens.map((tok) => tok.v).join(''), zero: false };
  if (tokens.some((tok) => tok.t === 'ch' && tok.v === '/')) return null;

  const percents = tokens.filter((tok) => tok.t === 'ch' && tok.v === '%').length;
  const exp = tokens.findIndex((tok, i) => tok.t === 'ch' && /^e$/i.test(tok.v) && /^[+-]$/.test(tokens[i + 1]?.v ?? ''));
  const mantissa = exp < 0 ? tokens : tokens.slice(0, exp);
  const point = mantissa.findIndex((tok) => tok.t === 'ch' && tok.v === '.');
  const last = mantissa.reduce((at, tok, i) => (isDigit(tok) ? i : at), -1);
  const intEnd = point < 0 ? last + 1 : point;

  // Commas between digits group thousands; commas right after the last digit scale down.
  let grouped = false;
  let scale = 0;
  const skip = new Set<number>();
  mantissa.forEach((tok, i) => {
    if (tok.t !== 'ch' || tok.v !== ',') return;
    skip.add(i);
    if (i > first && i < intEnd && mantissa.slice(i + 1, intEnd).some(isDigit)) grouped = true;
    else scale++;
  });

  const decimals = point < 0 ? 0 : mantissa.slice(point + 1).filter(isDigit).length;
  if (decimals > 30) return null;
  let x = (value * 100 ** percents) / 1000 ** scale;
  let exponent = 0;
  if (exp >= 0 && x !== 0) {
    exponent = Math.floor(Math.log10(x));
    x /= 10 ** exponent;
    if (Number(fixed(x, decimals)) >= 10) {
      x /= 10;
      exponent++;
    }
  }
  if (!(x < 1e21)) return null;
  const [int = '0', frac = ''] = fixed(x, decimals).split('.');
  let rest = int === '0' ? '' : int;

  // Integer part, filled from the right.
  let intText = '';
  let count = 0;
  const digit = (d: string): void => {
    intText = d + (grouped && count && count % 3 === 0 && d !== ' ' ? ',' : '') + intText;
    count++;
  };
  const leftmost = mantissa.slice(0, intEnd).findIndex(isDigit);
  for (let i = intEnd - 1; i >= 0; i--) {
    const tok = mantissa[i]!;
    if (skip.has(i)) continue;
    if (!isDigit(tok)) {
      intText = tok.v + intText;
      continue;
    }
    if (rest) {
      digit(rest.slice(-1));
      rest = rest.slice(0, -1);
    } else if (tok.v === '0') digit('0');
    else if (tok.v === '?') digit(' ');
    if (i === leftmost) {
      while (rest) {
        digit(rest.slice(-1));
        rest = rest.slice(0, -1);
      }
    }
  }
  // A code such as `.00` still shows the integer digits.
  if (leftmost < 0) intText += rest;

  // Whatever follows the last digit, such as `%` or a unit.
  let fracText = mantissa
    .slice(intEnd)
    .filter((_, i) => !skip.has(intEnd + i))
    .map((tok) => tok.v)
    .join('');
  if (point >= 0) {
    let n = 0;
    const parts = mantissa.slice(point + 1).map((tok, i) => {
      if (skip.has(point + 1 + i)) return '';
      if (!isDigit(tok)) return tok.v;
      const d = frac[n++]!;
      const trailing = /^0*$/.test(frac.slice(n - 1));
      if (!trailing || tok.v === '0') return d;
      return tok.v === '?' ? ' ' : '';
    });
    fracText = `.${parts.join('')}`;
  }

  let tail = '';
  if (exp >= 0) {
    const sign = exponent < 0 ? '-' : tokens[exp + 1]!.v === '+' ? '+' : '';
    const after = tokens.slice(exp + 2);
    const width = after.filter(isDigit).length;
    tail = `E${sign}${pad(Math.abs(exponent), width)}${after.filter((tok) => !isDigit(tok)).map((tok) => tok.v).join('')}`;
  }
  return { text: intText + fracText + tail, zero: /^0*$/.test(int + frac) };
}

/** What a number looks like under a format code. */
export function formatNumeric(n: number, code: string): string {
  if (isGeneral(code) || !Number.isFinite(n)) return formatNumber(n);
  const all = sections(code);
  if (all.length === 1 && all[0]!.tokens.some((tok) => tok.v === TEXT_FORMAT)) return formatNumber(n);
  let section = all[0]!;
  let sign = n < 0 ? '-' : '';
  if (n < 0 && all.length > 1) {
    section = all[1]!;
    sign = '';
  } else if (n === 0 && all.length > 2) section = all[2]!;

  if (isDateSection(section)) {
    return n < 0 || n > MAX_SERIAL ? formatNumber(n) : formatDate(section.tokens, n);
  }
  const out = layoutNumber(section.tokens, Math.abs(n));
  if (!out) return formatNumber(n);
  return (out.zero ? '' : sign) + out.text;
}

/** Text is shown as it is unless the code has a section for it, such as `@" 様"`. */
export function formatText(text: string, code: string): string {
  if (isGeneral(code)) return text;
  const all = sections(code);
  const section = all[3] ?? (all.length === 1 && all[0]!.tokens.some((tok) => tok.v === TEXT_FORMAT) ? all[0] : undefined);
  return section ? section.tokens.map((tok) => (tok.t === 'ch' && tok.v === TEXT_FORMAT ? text : tok.v)).join('') : text;
}

const two = (n: number): string => pad(n, 2);

/**
 * ISO text of a number shown as a date or time, for CSV and database tables.
 * Nothing the format hides is dropped. `null` when the number should be written as it is.
 */
export function isoFromSerial(serial: number, code: string): string | null {
  if (!isDateFormat(code) || !(serial >= 0 && serial <= MAX_SERIAL)) return null;
  const total = Math.round(serial * DAY_MS);
  const d = partsFromSerial(total / DAY_MS);
  const fraction = d.ms ? `.${pad(d.ms, 3)}` : '';
  const time = `${two(d.minute)}:${two(d.second)}${fraction}`;
  if (sections(code)[0]!.tokens.some((tok) => tok.t === 'elapsed')) {
    return `${two(Math.floor(total / 3_600_000))}:${time}`;
  }
  const timeShown = !hasDatePart(code) || /[hs]/i.test(sections(code)[0]!.tokens.map((t) => (t.t === 'ch' ? t.v : '')).join(''));
  if (total < DAY_MS) {
    // There is no day 0, so a plain 0 stays a number.
    return timeShown || total ? `${two(d.hour)}:${time}` : null;
  }
  const date = `${pad(d.year, 4)}-${two(d.month)}-${two(d.day)}`;
  const whole = d.hour === 0 && d.minute === 0 && d.second === 0 && d.ms === 0;
  return hasDatePart(code) && !timeShown && whole ? date : `${date} ${two(d.hour)}:${time}`;
}

/**
 * The code with one more or one less decimal place. `sample` is the value of the
 * cell, used when it has no format yet. `null` when decimals do not apply.
 */
export function adjustDecimals(code: string, delta: 1 | -1, sample: number): string | null {
  if (isGeneral(code)) {
    const text = formatNumber(sample);
    const current = /e/i.test(text) ? 0 : (text.split('.')[1]?.length ?? 0);
    const next = Math.min(30, Math.max(0, current + delta));
    return next ? `0.${'0'.repeat(next)}` : '0';
  }
  if (isDateFormat(code) || code === TEXT_FORMAT) return null;
  let out = code;
  // Back to front, so that earlier positions stay valid.
  for (const section of sections(code).reverse()) {
    const exp = section.tokens.findIndex((tok) => tok.t === 'ch' && /^e$/i.test(tok.v));
    const tokens = exp < 0 ? section.tokens : section.tokens.slice(0, exp);
    const point = tokens.findIndex((tok) => tok.t === 'ch' && tok.v === '.');
    const digits = tokens.flatMap((tok, i) => (isDigit(tok) && tok.t === 'ch' ? [{ i, at: tok.at }] : []));
    const lastDigit = digits[digits.length - 1];
    if (!lastDigit) continue;
    const decimals = digits.filter((d) => point >= 0 && d.i > point);
    const dot = point >= 0 ? (tokens[point] as { at: number }).at : -1;
    if (delta === 1) {
      if (decimals.length >= 30) continue;
      const at = decimals.length ? decimals[decimals.length - 1]!.at : point >= 0 ? dot : lastDigit.at;
      out = out.slice(0, at + 1) + (point >= 0 ? '0' : '.0') + out.slice(at + 1);
    } else if (decimals.length) {
      const at = decimals[decimals.length - 1]!.at;
      out = out.slice(0, at) + out.slice(at + 1);
      // The point goes with its last digit.
      if (decimals.length === 1) out = out.slice(0, dot) + out.slice(dot + 1);
    }
  }
  return out;
}
