import type { AppStoreState } from '../types/inventory.ts';

// IndexedDB persistence & File System Access API helpers for duplicate-free WPS/XLS/DOCX auto-save

export interface FileSystemWritableStreamLike {
  write: (data: BufferSource | Blob | string) => Promise<void>;
  close: () => Promise<void>;
}

export interface FileSystemFileHandleLike {
  kind: 'file';
  name: string;
  createWritable: () => Promise<FileSystemWritableStreamLike>;
  queryPermission?: (opts?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  requestPermission?: (opts?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
}

export interface FileSystemDirectoryHandleLike {
  kind: 'directory';
  name: string;
  getFileHandle: (
    name: string,
    options?: { create?: boolean }
  ) => Promise<FileSystemFileHandleLike>;
  queryPermission?: (opts?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  requestPermission?: (opts?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
}

export type StoredHandleRecord = {
  key: string;
  handle?: FileSystemDirectoryHandleLike | FileSystemFileHandleLike;
  payload?: AppStoreState;
};

const DB_NAME = 'dapurstok_fs_db';
const STORE_NAME = 'handles';
const DIR_KEY = 'export_directory';
const MASTER_FILE_KEY = 'master_file';
const STORE_BACKUP_KEY = 'app_store_backup';

function openHandleDB(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB tidak tersedia'));
      return;
    }
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'key' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error ?? new Error('Gagal membuka IndexedDB'));
  });
}

export async function saveStoreBackupIdb(state: AppStoreState): Promise<void> {
  try {
    const db = await openHandleDB();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).put({ key: STORE_BACKUP_KEY, payload: state });
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Ignore IDB errors
  }
}

export async function loadStoreBackupIdb(): Promise<AppStoreState | null> {
  try {
    const db = await openHandleDB();
    const res = await new Promise<StoredHandleRecord | undefined>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(STORE_BACKUP_KEY);
      req.onsuccess = () => resolve(req.result as StoredHandleRecord | undefined);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return res?.payload ?? null;
  } catch {
    return null;
  }
}

export async function saveDirectoryHandle(
  handle: FileSystemDirectoryHandleLike
): Promise<void> {
  const db = await openHandleDB();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).put({ key: DIR_KEY, handle });
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
  db.close();
}

export async function loadDirectoryHandle(): Promise<FileSystemDirectoryHandleLike | null> {
  try {
    const db = await openHandleDB();
    const res = await new Promise<StoredHandleRecord | undefined>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(DIR_KEY);
      req.onsuccess = () => resolve(req.result as StoredHandleRecord | undefined);
      req.onerror = () => reject(req.error);
    });
    db.close();
    if (res?.handle && res.handle.kind === 'directory') {
      return res.handle;
    }
  } catch {
    // Ignore IDB errors
  }
  return null;
}

export async function clearDirectoryHandle(): Promise<void> {
  try {
    const db = await openHandleDB();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete(DIR_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Ignore
  }
}

export async function saveMasterFileHandle(
  handle: FileSystemFileHandleLike
): Promise<void> {
  const db = await openHandleDB();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    tx.objectStore(STORE_NAME).put({ key: MASTER_FILE_KEY, handle });
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
  db.close();
}

export async function loadMasterFileHandle(): Promise<FileSystemFileHandleLike | null> {
  try {
    const db = await openHandleDB();
    const res = await new Promise<StoredHandleRecord | undefined>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(MASTER_FILE_KEY);
      req.onsuccess = () => resolve(req.result as StoredHandleRecord | undefined);
      req.onerror = () => reject(req.error);
    });
    db.close();
    if (res?.handle && res.handle.kind === 'file') {
      return res.handle;
    }
  } catch {
    // Ignore IDB errors
  }
  return null;
}

export async function clearMasterFileHandle(): Promise<void> {
  try {
    const db = await openHandleDB();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete(MASTER_FILE_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Ignore
  }
}

export async function ensureHandleWritePermission(
  handle: FileSystemDirectoryHandleLike | FileSystemFileHandleLike,
  allowPrompt: boolean
): Promise<boolean> {
  try {
    if (handle.queryPermission) {
      const state = await handle.queryPermission({ mode: 'readwrite' });
      if (state === 'granted') return true;
    }
    if (allowPrompt && handle.requestPermission) {
      const reqState = await handle.requestPermission({ mode: 'readwrite' });
      return reqState === 'granted';
    }
  } catch {
    return false;
  }
  return false;
}

export async function writeBytesToFileHandle(
  handle: FileSystemFileHandleLike,
  bytes: Uint8Array
): Promise<void> {
  const writable = await handle.createWritable();
  await writable.write(bytes.slice().buffer);
  await writable.close();
}
