/**
 * Several workbooks, one record each. Layout:
 * - `meta[id]`      → BookMeta (enough to list books without reading them)
 * - `workbooks[id]` → Workbook
 * - `state.last`    → id of the book opened last; `state.migrated` → the old single record was imported
 * - `workbooks.default` is the record of the single-workbook version. It is never changed or removed.
 */
import { cleanWorkbook, isWorkbook, newWorkbook, type Workbook } from './model';

export type StoreName = 'workbooks' | 'meta' | 'state';

export interface Write {
  store: StoreName;
  key: string;
  /** `undefined` deletes. */
  value?: unknown;
}

/** The little that is needed from storage. */
export interface Kv {
  get(store: StoreName, key: string): Promise<unknown>;
  values(store: StoreName): Promise<unknown[]>;
  /** All or nothing. */
  write(writes: Write[]): Promise<void>;
}

export interface BookMeta {
  id: string;
  name: string;
  /** Milliseconds since the epoch. */
  createdAt: number;
  updatedAt: number;
}

export interface Book {
  meta: BookMeta;
  wb: Workbook;
}

export interface NewBook {
  name: string;
  wb: Workbook;
  createdAt?: number;
  updatedAt?: number;
}

export const LEGACY_KEY = 'default';
export const LEGACY_BOOK_ID = 'book-legacy';
export const MAX_BOOK_NAME = 100;

const newBookId = (): string => `book-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;

const isMeta = (value: unknown): value is BookMeta => {
  const m = value as BookMeta;
  return !!m && typeof m.id === 'string' && typeof m.name === 'string';
};

export function uniqueBookName(taken: string[], base: string): string {
  const used = new Set(taken.map((n) => n.toLowerCase()));
  const clean = base.trim().slice(0, MAX_BOOK_NAME) || 'Book';
  let name = clean;
  for (let n = 2; used.has(name.toLowerCase()); n++) {
    name = `${clean.slice(0, MAX_BOOK_NAME - String(n).length - 3)} (${n})`;
  }
  return name;
}

/** First free "Book1", "Book2", … */
export function nextBookName(taken: string[], label: (n: number) => string): string {
  const used = new Set(taken.map((n) => n.toLowerCase()));
  let n = 1;
  while (used.has(label(n).toLowerCase())) n++;
  return label(n);
}

export function makeBook(name: string, wb: Workbook = newWorkbook(), now = Date.now(), id = newBookId()): Book {
  return { meta: { id, name, createdAt: now, updatedAt: now }, wb };
}

/** Most recently updated first. */
export async function listBooks(kv: Kv): Promise<BookMeta[]> {
  return (await kv.values('meta')).filter(isMeta).sort((a, b) => b.updatedAt - a.updatedAt);
}

/** Turns a stored value into a usable workbook, or `null`. */
function readWorkbook(value: unknown): Workbook | null {
  if (!isWorkbook(value)) return null;
  value.active = Math.min(Math.max(0, value.active), value.sheets.length - 1);
  return cleanWorkbook(value);
}

export async function loadBook(kv: Kv, id: string): Promise<Book | null> {
  const meta = await kv.get('meta', id);
  const wb = readWorkbook(await kv.get('workbooks', id));
  return isMeta(meta) && wb ? { meta, wb } : null;
}

/**
 * Whether the stored workbook of a listed book cannot be used. Storage errors are
 * thrown, so that a failing read is never taken for a damaged book.
 */
export async function isBroken(kv: Kv, id: string): Promise<boolean> {
  const meta = await kv.get('meta', id);
  const value = await kv.get('workbooks', id);
  try {
    return !isMeta(meta) || !readWorkbook(value);
  } catch {
    return true;
  }
}

/** Removes a book only if it still cannot be read; `false` leaves it as it is. */
export async function deleteBrokenBook(kv: Kv, id: string): Promise<boolean> {
  if (!(await isBroken(kv, id))) return false;
  await deleteBook(kv, id);
  return true;
}

const bookWrites = ({ meta, wb }: Book): Write[] => [
  { store: 'meta', key: meta.id, value: meta },
  { store: 'workbooks', key: meta.id, value: wb },
];

export const saveBook = (kv: Kv, book: Book): Promise<void> => kv.write(bookWrites(book));

/** A `replacement` is stored in the same transaction, so there is never a moment without it. */
export const deleteBook = (kv: Kv, id: string, replacement?: Book): Promise<void> =>
  kv.write([
    { store: 'meta', key: id },
    { store: 'workbooks', key: id },
    ...(replacement ? bookWrites(replacement) : []),
  ]);

export const setLastBook = (kv: Kv, id: string): Promise<void> => kv.write([{ store: 'state', key: 'last', value: id }]);

/** Adds books without touching existing ones; all of them or none. */
export async function addBooks(kv: Kv, books: NewBook[], now = Date.now()): Promise<Book[]> {
  const taken = (await listBooks(kv)).map((m) => m.name);
  const added = books.map((b) => {
    const name = uniqueBookName(taken, b.name);
    taken.push(name);
    const book = makeBook(name, b.wb, now);
    book.meta.createdAt = b.createdAt ?? now;
    book.meta.updatedAt = b.updatedAt ?? now;
    return book;
  });
  await kv.write(added.flatMap(bookWrites));
  return added;
}

export type Migration =
  /** Nothing to do (or done earlier). */
  | { kind: 'none' }
  /** Old data that cannot be read is left where it is. */
  | { kind: 'unreadable' }
  /** Only the flag is missing: the book is there already and must not be overwritten. */
  | { kind: 'mark' }
  | { kind: 'import'; book: Book };

export function planMigration(
  legacy: unknown,
  migrated: boolean,
  hasLegacyBook: boolean,
  name: string,
  now: number,
): Migration {
  if (migrated || legacy === undefined) return { kind: 'none' };
  if (hasLegacyBook) return { kind: 'mark' };
  const wb = readWorkbook(structuredClone(legacy));
  return wb ? { kind: 'import', book: makeBook(name, wb, now, LEGACY_BOOK_ID) } : { kind: 'unreadable' };
}

export interface Opened {
  book: Book;
  /** The book is only in memory and still has to be saved. */
  unsaved: boolean;
  /** Storage could not be used. */
  error: unknown;
  /** Names of books that exist but cannot be read. */
  unreadable: string[];
  legacyUnreadable: boolean;
}

/**
 * Migrates old data and opens the last book. Never fails and never writes over
 * a record that could not be read.
 */
export async function openLibrary(kv: Kv, label: (n: number) => string, now = Date.now()): Promise<Opened> {
  const result = { unsaved: false, error: null as unknown, unreadable: [] as string[], legacyUnreadable: false };
  let migration: Migration = { kind: 'none' };
  try {
    migration = planMigration(
      await kv.get('workbooks', LEGACY_KEY),
      (await kv.get('state', 'migrated')) === true,
      (await kv.get('meta', LEGACY_BOOK_ID)) !== undefined,
      label(1),
      now,
    );
    result.legacyUnreadable = migration.kind === 'unreadable';
    if (migration.kind === 'import' || migration.kind === 'mark') {
      // One transaction: the flag is set only if the new records are stored.
      const imported: Write[] =
        migration.kind === 'import'
          ? [...bookWrites(migration.book), { store: 'state', key: 'last', value: LEGACY_BOOK_ID }]
          : [];
      await kv.write([...imported, { store: 'state', key: 'migrated', value: true }]);
    }

    const books = await listBooks(kv);
    const last = await kv.get('state', 'last');
    for (const meta of [...books.filter((m) => m.id === last), ...books.filter((m) => m.id !== last)]) {
      const book = await loadBook(kv, meta.id).catch(() => null);
      if (!book) {
        result.unreadable.push(meta.name);
        continue;
      }
      await setLastBook(kv, meta.id).catch(() => {});
      return { ...result, book };
    }
    const book = makeBook(
      nextBookName(
        books.map((m) => m.name),
        label,
      ),
      newWorkbook(),
      now,
    );
    await kv.write([...bookWrites(book), { store: 'state', key: 'last', value: book.meta.id }]);
    return { ...result, book };
  } catch (error) {
    // Show the old data if it is there; it keeps its id, so it is not imported twice.
    const book = migration.kind === 'import' ? migration.book : makeBook(label(1), newWorkbook(), now);
    return { ...result, book, unsaved: migration.kind === 'import', error };
  }
}
