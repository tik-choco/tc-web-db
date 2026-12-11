import { isWorkbook, type Workbook } from './model';

/** Kept apart from PGlite's own IndexedDB database. */
const DB_NAME = 'tc-db-sheets';
const STORE = 'workbooks';
const KEY = 'default';

function open(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => request.result.createObjectStore(STORE);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function run<T>(mode: IDBTransactionMode, work: (store: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const db = await open();
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction(STORE, mode);
      const request = work(tx.objectStore(STORE));
      tx.oncomplete = () => resolve(request.result);
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error);
    });
  } finally {
    db.close();
  }
}

/** `null` when nothing usable is stored. */
export async function loadWorkbook(): Promise<Workbook | null> {
  const value = await run('readonly', (store) => store.get(KEY));
  if (!isWorkbook(value)) return null;
  value.active = Math.min(Math.max(0, value.active), value.sheets.length - 1);
  return value;
}

export async function saveWorkbook(wb: Workbook): Promise<void> {
  await run('readwrite', (store) => store.put(wb, KEY));
}
