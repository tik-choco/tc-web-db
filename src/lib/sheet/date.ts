/**
 * Dates as Excel serial numbers (1900 date system, including the non-existent
 * 1900-02-29 as serial 60). Everything is computed in UTC, so the time zone of
 * the machine never changes a value.
 */
export const DAY_MS = 86_400_000;
/** 9999-12-31, the last date Excel can show. */
export const MAX_SERIAL = 2_958_465;

const EPOCH = Date.UTC(1899, 11, 31);

/** Month is 1-based; months and days out of range roll over, as in Excel's DATE. */
export function serialFromYmd(year: number, month: number, day: number): number {
  // Counting from the start of the month keeps the 1900 leap-year quirk right.
  let start = (Date.UTC(year, month - 1, 1) - EPOCH) / DAY_MS;
  if (start >= 60) start += 1;
  return start + day - 1;
}

export interface DateParts {
  year: number;
  month: number;
  day: number;
  hour: number;
  minute: number;
  second: number;
  ms: number;
  /** 0 is Sunday. Matches Excel, which is one day off before 1900-03-01. */
  weekday: number;
}

export function partsFromSerial(serial: number): DateParts {
  const total = Math.round(serial * DAY_MS);
  const days = Math.floor(total / DAY_MS);
  const rest = total - days * DAY_MS;
  let year = 1900;
  let month = 1;
  let day = 0;
  if (days === 60) {
    month = 2;
    day = 29;
  } else if (days !== 0) {
    const date = new Date(EPOCH + (days > 60 ? days - 1 : days) * DAY_MS);
    year = date.getUTCFullYear();
    month = date.getUTCMonth() + 1;
    day = date.getUTCDate();
  }
  return {
    year,
    month,
    day,
    hour: Math.floor(rest / 3_600_000),
    minute: Math.floor(rest / 60_000) % 60,
    second: Math.floor(rest / 1000) % 60,
    ms: rest % 1000,
    weekday: (((days - 1) % 7) + 7) % 7,
  };
}

const DATE = /^(\d{4})([-/])(\d{1,2})\2(\d{1,2})(?:(?: +|T)(\d{1,2}):(\d{2})(?::(\d{2})(\.\d+)?)?)?$/;
const TIME = /^(\d{1,4}):(\d{2})(?::(\d{2})(\.\d+)?)?$/;

const daysInMonth = (year: number, month: number): number =>
  year === 1900 && month === 2 ? 29 : new Date(Date.UTC(year, month, 0)).getUTCDate();

export interface ParsedDate {
  serial: number;
  /** Format code that shows the value the way it was typed. */
  format: string;
}

const clock = (hour: string, minute: string, second = '0', fraction = ''): number | null =>
  Number(minute) < 60 && Number(second) < 60
    ? (Number(hour) * 3600 + Number(minute) * 60 + Number(second) + Number(fraction || 0)) / 86_400
    : null;

/** Reads `2026-12-11`, `2026/12/11 9:30`, `9:30` and the like; `null` for anything else. */
export function parseDateInput(text: string): ParsedDate | null {
  const time = TIME.exec(text);
  if (time) {
    const serial = clock(time[1]!, time[2]!, time[3], time[4]);
    if (serial === null) return null;
    const hours = Number(time[1]) >= 24 ? '[h]' : 'h';
    return { serial, format: `${hours}:mm${time[3] === undefined ? '' : ':ss'}` };
  }
  const m = DATE.exec(text);
  if (!m) return null;
  const [, y, sep, mo, d, hour, minute, second, fraction] = m;
  const year = Number(y);
  const month = Number(mo);
  const day = Number(d);
  if (year < 1900 || month < 1 || month > 12 || day < 1 || day > daysInMonth(year, month)) return null;
  const slash = sep === '/';
  const padded = [mo!, d!].some((part) => part.startsWith('0'));
  let format = slash ? (padded ? 'yyyy/mm/dd' : 'yyyy/m/d') : 'yyyy-mm-dd';
  let serial = serialFromYmd(year, month, day);
  if (hour !== undefined) {
    const rest = Number(hour) < 24 ? clock(hour, minute!, second, fraction) : null;
    if (rest === null) return null;
    serial += rest;
    format += `${slash && !padded ? ' h' : ' hh'}:mm${second === undefined ? '' : ':ss'}`;
  }
  return { serial, format };
}

/** Today and the time now on this machine, as typed by Ctrl+; and Ctrl+Shift+;. */
export function nowInputs(now = new Date()): { date: string; time: string } {
  const two = (n: number): string => String(n).padStart(2, '0');
  return {
    date: `${now.getFullYear()}-${two(now.getMonth() + 1)}-${two(now.getDate())}`,
    time: `${now.getHours()}:${two(now.getMinutes())}`,
  };
}
