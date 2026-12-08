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

/** Recent files with a handle beyond this many are forgotten. */
const MAX_RECENT = 30;

function allFiles(): Promise<StoredFile[]> {
  return transact('readonly', (store) => store.getAll() as IDBRequest<StoredFile[]>);
}

/** The stored record of the same file on disk, if any. */
async function findSameFile(handle: FileSystemFileHandle): Promise<StoredFile | undefined> {
  for (const record of await allFiles()) {
    if (record.handle && (await record.handle.isSameEntry(handle).catch(() => false))) return record;
  }
  return undefined;
}

/**
 * Stores a file to open and returns its id. A file already stored (the same file on disk) keeps
 * its id, so its open tab can be found and the recent list has no duplicates.
 */
export async function putFile(source: FileSource): Promise<string> {
  const existing = source.handle && (await findSameFile(source.handle));
  const record: StoredFile = existing
    ? { ...existing, name: source.name, handle: source.handle, opened: Date.now() }
    : { ...source, id: crypto.randomUUID(), opened: Date.now() };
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

/** Files opened before that can be opened again (those with a handle), most recent first. */
export async function recentFiles(): Promise<StoredFile[]> {
  return (await allFiles()).filter((record) => record.handle).sort((a, b) => b.opened - a.opened);
}

export async function removeFile(id: string): Promise<void> {
  await transact('readwrite', (store) => store.delete(id));
}

/** Removes old file copies and all but the most recent files with a handle. */
export async function pruneFiles(): Promise<void> {
  const all = await allFiles();
  const staleCopies = all.filter((record) => !record.handle && Date.now() - record.opened > SNAPSHOT_TTL);
  const oldRecent = (await recentFiles()).slice(MAX_RECENT);
  for (const record of [...staleCopies, ...oldRecent]) await removeFile(record.id);
}
