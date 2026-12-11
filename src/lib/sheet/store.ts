/** IndexedDB backing of the workbook library. Kept apart from PGlite's own database. */
import type { Kv, StoreName, Write } from './library';

const DB_NAME = 'tc-db-sheets';
const VERSION = 2;
const STORES: StoreName[] = ['workbooks', 'meta', 'state'];

function open(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, VERSION);
    // Only adds what is missing: existing stores and their records stay.
    request.onupgradeneeded = () => {
      for (const name of STORES) {
        if (!request.result.objectStoreNames.contains(name)) request.result.createObjectStore(name);
      }
    };
    request.onsuccess = () => {
      const db = request.result;
      db.onversionchange = () => db.close();
      resolve(db);
    };
    request.onerror = () => reject(request.error);
  });
}

/** Resolves once the transaction has committed. */
async function run<T>(stores: StoreName[], mode: IDBTransactionMode, work: (tx: IDBTransaction) => () => T): Promise<T> {
  const db = await open();
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction(stores, mode);
      const fail = (): void => reject(tx.error ?? new Error('IndexedDB: transaction aborted'));
      tx.onerror = fail;
      tx.onabort = fail;
      let result: () => T;
      tx.oncomplete = () => resolve(result());
      try {
        result = work(tx);
      } catch (e) {
        // E.g. a value that cannot be cloned: nothing of this transaction is kept.
        tx.abort();
        reject(e);
      }
    });
  } finally {
    db.close();
  }
}

export const indexedDbKv: Kv = {
  get: (store, key) =>
    run([store], 'readonly', (tx) => {
      const request = tx.objectStore(store).get(key);
      return () => request.result as unknown;
    }),
  values: (store) =>
    run([store], 'readonly', (tx) => {
      const request = tx.objectStore(store).getAll();
      return () => request.result as unknown[];
    }),
  write: (writes: Write[]) =>
    run([...new Set(writes.map((w) => w.store))], 'readwrite', (tx) => {
      for (const w of writes) {
        if (w.value === undefined) tx.objectStore(w.store).delete(w.key);
        else tx.objectStore(w.store).put(w.value, w.key);
      }
      return () => undefined;
    }),
};
