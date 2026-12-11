/** Text files from Japanese Windows are often Shift_JIS (CP932) rather than UTF-8. */
export type TextEncoding = 'utf-8' | 'shift_jis';

/**
 * UTF-8 when the bytes are valid UTF-8, Shift_JIS otherwise. The browser's
 * `shift_jis` decoder is Windows code page 932. A UTF-8 BOM is removed.
 */
export function decodeText(bytes: Uint8Array): { text: string; encoding: TextEncoding } {
  try {
    return { text: new TextDecoder('utf-8', { fatal: true }).decode(bytes), encoding: 'utf-8' };
  } catch {
    return { text: new TextDecoder('shift_jis').decode(bytes), encoding: 'shift_jis' };
  }
}
