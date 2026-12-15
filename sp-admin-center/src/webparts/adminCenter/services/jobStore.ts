/**
 * Where long scans keep their progress: IndexedDB (hundreds of MB available, survives closing
 * the browser) with localStorage (about 5 MB) as the fallback when IndexedDB is unavailable.
 * Each job is written as one record, so what is saved is always consistent with itself.
 */

const DB_NAME = 'spAdminCenter';
/** v1: matrixRows. v2: + jobs. */
const DB_VERSION = 2;
export const MATRIX_ROWS = 'matrixRows';
export const JOBS = 'jobs';

export function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('No IndexedDB'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      [MATRIX_ROWS, JOBS].forEach((s) => {
        if (!req.result.objectStoreNames.contains(s)) {
          req.result.createObjectStore(s);
        }
      });
    };
    req.onsuccess = () => {
      const db = req.result;
      // Another tab upgrading the database must not be blocked by this one.
      db.onversionchange = () => db.close();
      resolve(db);
    };
    req.onerror = () => reject(req.error);
    req.onblocked = () => reject(new Error('IndexedDB blocked'));
  });
}

export async function idbRequest<T>(store: string, mode: IDBTransactionMode, fn: (s: IDBObjectStore) => IDBRequest<T> | undefined): Promise<T | undefined> {
  const db = await openDb();
  try {
    return await new Promise<T | undefined>((resolve, reject) => {
      const t = db.transaction(store, mode);
      const r = fn(t.objectStore(store));
      t.oncomplete = () => resolve(r ? r.result : undefined);
      t.onerror = () => reject(t.error);
      t.onabort = () => reject(t.error);
    });
  } finally {
    db.close();
  }
}

function lsGet<T>(key: string): T | undefined {
  try {
    const raw = window.localStorage.getItem(key);
    return raw ? (JSON.parse(raw) as T) : undefined;
  } catch {
    return undefined;
  }
}

function lsRemove(keys: string[]): void {
  try {
    keys.forEach((k) => window.localStorage.removeItem(k));
  } catch {
    /* nothing saved */
  }
}

/** Saves a record. false when the browser refused (private window, storage full). */
export async function storeRecord(key: string, value: unknown): Promise<boolean> {
  try {
    await idbRequest(JOBS, 'readwrite', (s) => s.put(value, key));
    // An older copy in localStorage (before IndexedDB was used) must not come back later.
    lsRemove([key]);
    return true;
  } catch {
    try {
      window.localStorage.setItem(key, JSON.stringify(value));
      return true;
    } catch {
      return false;
    }
  }
}

/** Reads a record from IndexedDB, else from localStorage (older versions saved there). */
export async function readRecord<T>(key: string): Promise<T | undefined> {
  try {
    const v = await idbRequest<T>(JOBS, 'readonly', (s) => s.get(key) as IDBRequest<T>);
    if (v !== undefined && v !== null) {
      return v;
    }
  } catch {
    /* fall back */
  }
  return lsGet<T>(key);
}

export async function dropRecords(keys: string[]): Promise<void> {
  lsRemove(keys);
  try {
    await idbRequest(JOBS, 'readwrite', (s) => {
      keys.forEach((k) => s.delete(k));
      return undefined;
    });
  } catch {
    /* nothing saved */
  }
}

/** A job and its site list (stored apart: the list is written once, the job often). */
export async function loadJobRecord<J extends { v: number; total: number }>(jobKey: string, sitesKey: string): Promise<{ job: J; sites: Array<{ url: string; title: string }> } | undefined> {
  const [job, sites] = await Promise.all([readRecord<J>(jobKey), readRecord<Array<[string, string]>>(sitesKey)]);
  if (!job || job.v !== 1 || !Array.isArray(sites) || sites.length !== job.total) {
    return undefined;
  }
  return { job, sites: sites.map(([url, title]) => ({ url, title })) };
}

export async function saveJobRecord<J extends { saved: number }>(jobKey: string, sitesKey: string, job: J, sites?: Array<{ url: string; title: string }>): Promise<boolean> {
  if (sites && !(await storeRecord(sitesKey, sites.map((s) => [s.url, s.title])))) {
    return false;
  }
  job.saved = Date.now();
  return storeRecord(jobKey, job);
}

/** Saves many records in one transaction (IndexedDB only; false when it is unavailable). */
export async function storeMany(entries: Array<[string, unknown]>): Promise<boolean> {
  if (!entries.length) {
    return true;
  }
  try {
    await idbRequest(JOBS, 'readwrite', (s) => {
      entries.forEach(([k, v]) => s.put(v, k));
      return undefined;
    });
    return true;
  } catch {
    return false;
  }
}

/** Every record whose key starts with `prefix` (IndexedDB only), in one request. */
export async function readPrefix<T>(prefix: string): Promise<T[]> {
  try {
    const r = await idbRequest<T[]>(JOBS, 'readonly', (s) => s.getAll(IDBKeyRange.bound(prefix, prefix + '\uffff')) as IDBRequest<T[]>);
    return Array.isArray(r) ? r : [];
  } catch {
    return [];
  }
}

export async function dropPrefix(prefix: string): Promise<void> {
  try {
    await idbRequest(JOBS, 'readwrite', (s) => s.delete(IDBKeyRange.bound(prefix, prefix + '\uffff')));
  } catch {
    /* nothing saved */
  }
}
