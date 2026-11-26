// Files handed from one page to another (and kept across tab reloads), in IndexedDB: file
// handles cannot travel in a URL, but they can be stored and read back by id.
import type { FileSource } from './files';

export interface StoredFile extends FileSource {
  id: string;
  /** When the file was last opened (ms since epoch). */
  opened: number;
}

const DB_NAME = 'office-workbench';
const STORE = 'files';
/** Copies of files without a handle take up storage; drop them after this long. */
const SNAPSHOT_TTL = 7 * 24 * 60 * 60 * 1000;

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => request.result.createObjectStore(STORE, { keyPath: 'id' });
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function transact<T>(mode: IDBTransactionMode, fn: (store: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const db = await openDb();
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction(STORE, mode);
      const request = fn(tx.objectStore(STORE));
      tx.oncomplete = () => resolve(request.result);
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error);
    });
  } finally {
    db.close();
  }
}

export async function putFile(source: FileSource): Promise<string> {
  const record: StoredFile = { ...source, id: crypto.randomUUID(), opened: Date.now() };
  await transact('readwrite', (store) => store.put(record));
  return record.id;
}

/** Replaces a stored file (e.g. after "Save as" points it at a new file). */
export async function updateFile(record: StoredFile): Promise<void> {
  await transact('readwrite', (store) => store.put(record));
}

export function getFile(id: string): Promise<StoredFile | undefined> {
  return transact('readonly', (store) => store.get(id) as IDBRequest<StoredFile | undefined>);
}

/** Removes old file copies (records with a handle are small and stay). */
export async function pruneFiles(): Promise<void> {
  const all = await transact('readonly', (store) => store.getAll() as IDBRequest<StoredFile[]>);
  const stale = all.filter((record) => !record.handle && Date.now() - record.opened > SNAPSHOT_TTL);
  for (const record of stale) await transact('readwrite', (store) => store.delete(record.id));
}
