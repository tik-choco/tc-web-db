export const quoteIdent = (name: string): string => `"${name.replaceAll('"', '""')}"`;

export const qualified = (t: { schema: string; name: string }): string =>
  `${quoteIdent(t.schema)}.${quoteIdent(t.name)}`;
