/** Numbers typed the way people write them: `50%`, `1,200`, `¥1,200`. */
export interface ParsedNumber {
  /** Raw input to store, a plain number. */
  value: string;
  /** Format code that shows it the way it was typed. */
  format: string;
}

/** Digits with optional well-placed thousands separators. */
const AMOUNT = '(?:[1-9]\\d{0,2}(?:,\\d{3})+|\\d+)(?:\\.\\d*)?|\\.\\d+';
const PERCENT = new RegExp(`^([+-])?\\s*(${AMOUNT})\\s*[%％]$`);
const GROUPED = /^([+-])?([1-9]\d{0,2}(?:,\d{3})+(?:\.\d*)?)$/;
const YEN = new RegExp(`^([+-])?\\s*[¥￥]\\s*([+-])?\\s*(${AMOUNT})$`);

/** `null` when the text is not such a number, or a number would not keep all its digits. */
export function parseNumberInput(text: string): ParsedNumber | null {
  const input = text.trim();
  const percent = PERCENT.exec(input);
  const yen = percent ? null : YEN.exec(input);
  const grouped = percent || yen ? null : GROUPED.exec(input);
  if (yen && yen[1] && yen[2]) return null;

  const sign = (percent?.[1] ?? yen?.[1] ?? yen?.[2] ?? grouped?.[1]) === '-' ? '-' : '';
  const amount = percent?.[2] ?? yen?.[3] ?? grouped?.[2];
  if (amount === undefined) return null;

  const digits = amount.replaceAll(',', '');
  // A double keeps 15 significant digits: longer numbers stay text rather than be rounded.
  if (digits.replace('.', '').replace(/^0+/, '').replace(/0+$/, '').length > 15) return null;
  // The exponent form divides by 100 without binary rounding noise.
  const n = Number(percent ? `${sign}${digits}e-2` : `${sign}${digits}`);
  if (!Number.isFinite(n)) return null;

  const cents = (digits.split('.')[1] ?? '').length > 0 ? '.00' : '';
  const format = percent ? `0${cents}%` : yen ? `"¥"#,##0${cents};-"¥"#,##0${cents}` : `#,##0${cents}`;
  return { value: String(n), format };
}

const PERCENT_ENTRY = new RegExp(`^([+-])?\\s*(${AMOUNT})(?:e([+-]?\\d+))?\\s*[%％]?$`, 'i');

/** The raw number for text typed into a percent cell, with or without `%`; `null` when it is not a number. */
export function parsePercentEntry(text: string): string | null {
  const found = PERCENT_ENTRY.exec(text.trim());
  if (!found) return null;
  const [, sign, amount, exponent = '0'] = found;
  const n = Number(`${sign === '-' ? '-' : ''}${amount!.replaceAll(',', '')}e${Number(exponent) - 2}`);
  return Number.isFinite(n) ? String(n) : null;
}

/**
 * A stored number written as a percentage. Only the decimal point moves, so the
 * text reads back as exactly the same number. `null` when `raw` is not a number.
 */
export function percentText(raw: string): string | null {
  if (!/^\s*[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?\s*$/i.test(raw) || !Number.isFinite(Number(raw))) return null;
  const [mantissa, exponent] = Number(raw).toExponential().split('e') as [string, string];
  const sign = mantissa.startsWith('-') ? '-' : '';
  const digits = mantissa.replace(/[-.]/g, '');
  // Where the point goes after multiplying by 100.
  const point = Number(exponent) + 3;
  if (digits === '0') return '0%';
  if (point > 21 || point < -20) return `${mantissa}e${Number(exponent) + 2}%`;
  if (point <= 0) return `${sign}0.${'0'.repeat(-point)}${digits}%`;
  if (point >= digits.length) return `${sign}${digits}${'0'.repeat(point - digits.length)}%`;
  return `${sign}${digits.slice(0, point)}.${digits.slice(point)}%`;
}
