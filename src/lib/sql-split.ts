export interface Statement {
  sql: string;
  /** Data lines of a `COPY ... FROM stdin` block. */
  copyData?: string;
}

const lineEnd = (src: string, from: number): number => {
  const i = src.indexOf('\n', from);
  return i < 0 ? src.length : i;
};

function skipBlockComment(src: string, from: number): number {
  let depth = 0;
  let i = from;
  while (i < src.length) {
    if (src[i] === '/' && src[i + 1] === '*') {
      depth++;
      i += 2;
    } else if (src[i] === '*' && src[i + 1] === '/') {
      depth--;
      i += 2;
      if (depth === 0) return i;
    } else i++;
  }
  return i;
}

function skipQuoted(src: string, from: number, quote: string, backslash: boolean): number {
  let i = from + 1;
  while (i < src.length) {
    if (backslash && src[i] === '\\') i += 2;
    else if (src[i] !== quote) i++;
    else if (src[i + 1] === quote) i += 2;
    else return i + 1;
  }
  return src.length;
}

function readCopyData(src: string, from: number): { data: string; next: number } {
  let pos = from;
  while (pos < src.length) {
    const after = src[pos + 2];
    if (src[pos] === '\\' && src[pos + 1] === '.' && (after === undefined || after === '\n' || after === '\r')) {
      return { data: src.slice(from, pos), next: lineEnd(src, pos) };
    }
    pos = lineEnd(src, pos) + 1;
  }
  throw new Error('Unterminated COPY data');
}

/** Splits a SQL script or a plain-format pg_dump into statements. */
export function splitSql(src: string): Statement[] {
  const out: Statement[] = [];
  let start = -1;
  let i = src.charCodeAt(0) === 0xfeff ? 1 : 0;
  while (i < src.length) {
    const c = src[i]!;
    if (c === '-' && src[i + 1] === '-') {
      i = lineEnd(src, i);
    } else if (c === '/' && src[i + 1] === '*') {
      i = skipBlockComment(src, i);
    } else if (c === '\\' && start < 0) {
      i = lineEnd(src, i); // psql meta command
    } else if (c === ';') {
      if (start >= 0) {
        const sql = src.slice(start, i).trimEnd();
        if (/^COPY\s/i.test(sql) && /\sFROM\s+stdin\b/i.test(sql)) {
          const copy = readCopyData(src, lineEnd(src, i) + 1);
          out.push({ sql, copyData: copy.data });
          i = copy.next;
        } else out.push({ sql });
      }
      start = -1;
      i++;
    } else if (/\s/.test(c)) {
      i++;
    } else {
      if (start < 0) start = i;
      if (c === "'") {
        const escapeString = /[eE]/.test(src[i - 1] ?? '') && !/[\w$]/.test(src[i - 2] ?? '');
        i = skipQuoted(src, i, "'", escapeString);
      } else if (c === '"') {
        i = skipQuoted(src, i, '"', false);
      } else if (c === '$' && !/[\w$]/.test(src[i - 1] ?? '')) {
        const tag = /^\$([A-Za-z_\u0080-￿][\w\u0080-￿]*)?\$/.exec(src.slice(i, i + 128))?.[0];
        if (tag) {
          const end = src.indexOf(tag, i + tag.length);
          i = end < 0 ? src.length : end + tag.length;
        } else i++;
      } else i++;
    }
  }
  if (start >= 0) out.push({ sql: src.slice(start).trimEnd() });
  return out;
}
