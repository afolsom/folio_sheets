import { createEmptyWorkbook } from '../spreadsheet/formulaEngine';
import { SqliteSession } from '../spreadsheet/sqliteClient';
import type { FileKind, StorageBackend, WorkspaceEntry } from '../spreadsheet/types';

// Minimal TypeScript augmentations for File System Access API
interface FSHandleWithPerm extends FileSystemHandle {
  queryPermission?: (desc: { mode: 'read' | 'readwrite' }) => Promise<PermissionState>;
  requestPermission?: (desc: { mode: 'read' | 'readwrite' }) => Promise<PermissionState>;
  move?: (
    target: FileSystemDirectoryHandle | string,
    newName?: string,
  ) => Promise<void>;
}

interface FSDirectoryHandleExtended extends FileSystemDirectoryHandle {
  queryPermission?: (desc: { mode: 'read' | 'readwrite' }) => Promise<PermissionState>;
  requestPermission?: (desc: { mode: 'read' | 'readwrite' }) => Promise<PermissionState>;
  move?: (
    target: FileSystemDirectoryHandle | string,
    newName?: string,
  ) => Promise<void>;
}

const DB_NAME = 'ledgergrid-storage-v1';
const DB_VERSION = 1;
const STORE_HANDLES = 'handles';
const STORE_VFS = 'vfs';
const STORE_META = 'meta';

const ROOT_HANDLE_KEY = 'local-root-dir';
const LAST_OPENED_KEY = 'last-opened-file';
const VFS_SEEDED_KEY = 'vfs-seeded';
const VFS_STARTER_VERSION_KEY = 'vfs-starter-version';
const STARTER_VERSION = 3;

interface VfsRecord {
  path: string;
  type: 'file' | 'directory';
  content?: string;
  binary?: ArrayBuffer;
  size?: number;
  lastModified: number;
}

let dbPromise: Promise<IDBDatabase> | null = null;
let persistentStorageRequested = false;

function resetDBConnection() {
  if (dbPromise) {
    const prev = dbPromise;
    dbPromise = null;
    prev.then((db) => {
      try {
        db.close();
      } catch {
        // Ignore close errors
      }
    }).catch(() => {
      // Ignore pending open errors
    });
  }
}

function isClosingConnectionError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const name = (err as { name?: string }).name;
  const msg = String((err as { message?: string }).message || '').toLowerCase();
  return name === 'InvalidStateError' || msg.includes('closing') || msg.includes('closed');
}

function openDB(): Promise<IDBDatabase> {
  if (!dbPromise) {
    dbPromise = new Promise((resolve, reject) => {
      if (typeof indexedDB === 'undefined') {
        dbPromise = null;
        reject(new Error('IndexedDB is unavailable in this browser context.'));
        return;
      }
      let req: IDBOpenDBRequest;
      try {
        req = indexedDB.open(DB_NAME, DB_VERSION);
      } catch (err) {
        dbPromise = null;
        reject(err);
        return;
      }
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE_HANDLES)) {
          db.createObjectStore(STORE_HANDLES);
        }
        if (!db.objectStoreNames.contains(STORE_VFS)) {
          db.createObjectStore(STORE_VFS, { keyPath: 'path' });
        }
        if (!db.objectStoreNames.contains(STORE_META)) {
          db.createObjectStore(STORE_META);
        }
      };
      req.onblocked = () => {
        dbPromise = null;
        reject(new Error('Database upgrade blocked by another open tab.'));
      };
      req.onsuccess = () => {
        const db = req.result;
        db.onversionchange = () => {
          try {
            db.close();
          } catch {
            // Ignore close errors
          }
          dbPromise = null;
        };
        db.onclose = () => {
          dbPromise = null;
        };
        resolve(db);
      };
      req.onerror = () => {
        dbPromise = null;
        reject(req.error);
      };
    });
  }
  return dbPromise;
}

async function runIdbOp<T>(fn: (db: IDBDatabase) => Promise<T>): Promise<T> {
  try {
    const db = await openDB();
    return await fn(db);
  } catch (err) {
    if (isClosingConnectionError(err)) {
      resetDBConnection();
      const db = await openDB();
      return await fn(db);
    }
    throw err;
  }
}

async function idbGet<T>(store: string, key: string): Promise<T | undefined> {
  return runIdbOp(
    (db) =>
      new Promise<T | undefined>((resolve, reject) => {
        const tx = db.transaction(store, 'readonly');
        const req = tx.objectStore(store).get(key);
        req.onsuccess = () => resolve(req.result as T | undefined);
        req.onerror = () => reject(req.error);
        tx.onabort = () => reject(tx.error ?? new Error('IndexedDB read aborted'));
      }),
  );
}

async function idbPut<T>(store: string, value: T, key?: string): Promise<void> {
  return runIdbOp(
    (db) =>
      new Promise<void>((resolve, reject) => {
        const tx = db.transaction(store, 'readwrite');
        const os = tx.objectStore(store);
        if (key !== undefined) os.put(value, key);
        else os.put(value);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error ?? new Error('IndexedDB write aborted'));
      }),
  );
}

async function idbDelete(store: string, key: string): Promise<void> {
  return runIdbOp(
    (db) =>
      new Promise<void>((resolve, reject) => {
        const tx = db.transaction(store, 'readwrite');
        tx.objectStore(store).delete(key);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error ?? new Error('IndexedDB delete aborted'));
      }),
  );
}

async function idbGetAll<T>(store: string): Promise<T[]> {
  return runIdbOp(
    (db) =>
      new Promise<T[]>((resolve, reject) => {
        const tx = db.transaction(store, 'readonly');
        const req = tx.objectStore(store).getAll();
        req.onsuccess = () => resolve((req.result as T[]) || []);
        req.onerror = () => reject(req.error);
        tx.onabort = () => reject(tx.error ?? new Error('IndexedDB read aborted'));
      }),
  );
}

/**
 * Ask Chrome / Chromium to mark origin storage as persistent so saved
 * folder handles and offline files are not evicted under disk pressure.
 */
export async function requestPersistentStorage(): Promise<boolean> {
  if (typeof navigator === 'undefined' || !navigator.storage?.persist) {
    return false;
  }
  try {
    if (navigator.storage.persisted) {
      const already = await navigator.storage.persisted();
      if (already) {
        persistentStorageRequested = true;
        return true;
      }
    }
    if (persistentStorageRequested) return false;
    persistentStorageRequested = true;
    return await navigator.storage.persist();
  } catch {
    return false;
  }
}

export function supportsLocalFolderAccess(): boolean {
  if (typeof window === 'undefined') return false;
  const win = window as unknown as { showDirectoryPicker?: unknown; isSecureContext?: boolean };
  return typeof win.showDirectoryPicker === 'function' && win.isSecureContext !== false;
}

export function supportsSaveFilePicker(): boolean {
  return typeof window !== 'undefined' && 'showSaveFilePicker' in window;
}

const WORKBOOK_EXT_RE = /\.(lgrid\.json|sheet\.json|lgrid)$/i;

export function getWorkbookExtension(name: string): string | null {
  const match = name.match(WORKBOOK_EXT_RE);
  return match ? match[0] : null;
}

export function getSidebarDisplayName(name: string, type: 'file' | 'directory'): string {
  if (type === 'directory') return name;
  if (classifyFileKind(name) !== 'workbook') return name;
  const stripped = name.replace(WORKBOOK_EXT_RE, '');
  return stripped || name;
}

export function stripSpreadsheetExtension(name: string): string {
  return name.replace(/\.(lgrid\.json|sheet\.json|lgrid|csv|tsv)$/i, '') || 'Untitled';
}

export function resolveSaveAsFileName(rawName: string, fileType: 'workbook' | 'csv'): string {
  const sanitized = rawName.trim().replace(/[\\/:*?"<>|]/g, '-');
  if (!sanitized) return '';
  if (fileType === 'workbook') {
    const base = sanitized.replace(/\.(csv|tsv)$/i, '').replace(/\.+$/, '');
    if (!base) return '';
    const lower = base.toLowerCase();
    if (lower.endsWith('.lgrid.json') || lower.endsWith('.sheet.json') || lower.endsWith('.lgrid')) {
      return base;
    }
    return `${base}.lgrid.json`;
  }
  const base = sanitized.replace(/\.(lgrid\.json|sheet\.json|lgrid|tsv)$/i, '').replace(/\.+$/, '');
  if (!base) return '';
  return base.toLowerCase().endsWith('.csv') ? base : `${base}.csv`;
}

export async function saveFileToDevice(
  fileName: string,
  content: string,
  fileType: 'workbook' | 'csv',
): Promise<'saved' | 'downloaded' | 'cancelled'> {
  const mime = fileType === 'workbook' ? 'application/json' : 'text/csv;charset=utf-8';
  if (supportsSaveFilePicker()) {
    try {
      const picker = (window as unknown as {
        showSaveFilePicker: (opts?: {
          suggestedName?: string;
          types?: Array<{ description: string; accept: Record<string, string[]> }>;
        }) => Promise<FileSystemFileHandle>;
      }).showSaveFilePicker;
      const handle = await picker({
        suggestedName: fileName,
        types:
          fileType === 'workbook'
            ? [
                {
                  description: 'FolioSheets Workbook (.lgrid.json)',
                  accept: { 'application/json': ['.lgrid.json', '.json'] },
                },
              ]
            : [
                {
                  description: 'CSV Spreadsheet (.csv)',
                  accept: { 'text/csv': ['.csv'] },
                },
              ],
      });
      const writable = await handle.createWritable();
      await writable.write(content);
      await writable.close();
      return 'saved';
    } catch (err) {
      if (err instanceof DOMException && err.name === 'AbortError') {
        return 'cancelled';
      }
      // Fall through to standard download if picker is blocked (e.g. iframe restrictions)
    }
  }

  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return 'downloaded';
}

export function classifyFileKind(name: string): FileKind {
  const lower = name.toLowerCase();
  if (lower.endsWith('.lgrid.json') || lower.endsWith('.sheet.json') || lower.endsWith('.lgrid')) {
    return 'workbook';
  }
  if (lower.endsWith('.csv')) return 'csv';
  if (lower.endsWith('.tsv')) return 'tsv';
  if (
    lower.endsWith('.db') ||
    lower.endsWith('.sqlite') ||
    lower.endsWith('.sqlite3') ||
    lower.endsWith('.s3db')
  ) {
    return 'sqlite';
  }
  if (lower.endsWith('.sql')) return 'sql';
  return 'text';
}

export function isSpreadsheetFile(name: string): boolean {
  const kind = classifyFileKind(name);
  return kind === 'workbook' || kind === 'csv' || kind === 'tsv';
}

export function isSqliteFile(name: string): boolean {
  return classifyFileKind(name) === 'sqlite';
}

export function isSqlFile(name: string): boolean {
  return classifyFileKind(name) === 'sql';
}

export function normalizePath(p: string): string {
  return p
    .split('/')
    .filter((s) => s.length > 0 && s !== '.')
    .join('/');
}

export function parentDirOf(p: string): string {
  const parts = normalizePath(p).split('/');
  parts.pop();
  return parts.join('/');
}

export function baseNameOf(p: string): string {
  const parts = normalizePath(p).split('/');
  return parts[parts.length - 1] || '';
}

export function joinPath(dir: string, name: string): string {
  const d = normalizePath(dir);
  const n = normalizePath(name);
  if (!d) return n;
  if (!n) return d;
  return `${d}/${n}`;
}

export function sortEntries(entries: WorkspaceEntry[]): WorkspaceEntry[] {
  return [...entries].sort((a, b) => {
    if (a.type !== b.type) return a.type === 'directory' ? -1 : 1;
    return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' });
  });
}

// --- Saved Handle & Last Opened File Persistence ---

export const MAX_SAVED_ROOT_FOLDERS = 5;
const SAVED_ROOTS_LEGACY_KEY = 'saved-root-folders';
const SAVED_ROOTS_META_KEY = 'saved-root-folders-meta';
const ACTIVE_ROOT_ID_KEY = 'active-root-folder-id';
const ROOT_HANDLE_PREFIX = 'root-dir:';

interface SavedRootFolderMeta {
  id: string;
  name: string;
  lastUsedAt: number;
}

export interface SavedRootFolder {
  id: string;
  name: string;
  handle: FileSystemDirectoryHandle | null;
  lastUsedAt: number;
}

function rootDirKey(id: string): string {
  return `${ROOT_HANDLE_PREFIX}${id}`;
}

function isValidDirHandle(val: unknown): val is FileSystemDirectoryHandle {
  if (!val || typeof val !== 'object') return false;
  const h = val as Partial<FileSystemDirectoryHandle>;
  return (
    h.kind === 'directory' &&
    typeof h.getDirectoryHandle === 'function' &&
    typeof h.values === 'function'
  );
}

function toMetaList(folders: SavedRootFolder[]): SavedRootFolderMeta[] {
  return folders.slice(0, MAX_SAVED_ROOT_FOLDERS).map((f) => ({
    id: f.id,
    name: f.name,
    lastUsedAt: f.lastUsedAt,
  }));
}

let rootStorageQueue: Promise<unknown> = Promise.resolve();

function runRootStorageSerialized<T>(fn: () => Promise<T>): Promise<T> {
  const next = rootStorageQueue.then(fn, fn);
  rootStorageQueue = next.then(
    () => undefined,
    () => undefined,
  );
  return next;
}

async function readSavedRootFolderHandle(id: string): Promise<FileSystemDirectoryHandle | null> {
  try {
    const h = await idbGet<FileSystemDirectoryHandle>(STORE_HANDLES, rootDirKey(id));
    return isValidDirHandle(h) ? h : null;
  } catch {
    return null;
  }
}

async function readSavedRootFoldersUnsafe(): Promise<SavedRootFolder[]> {
  // 1. Primary path: metadata list in STORE_META + one IndexedDB key per handle
  //    so one corrupted/evicted handle never wipes or hides the others.
  const metaList = await idbGet<SavedRootFolderMeta[]>(STORE_META, SAVED_ROOTS_META_KEY);
  if (Array.isArray(metaList)) {
    const sliced = metaList
      .filter(
        (m): m is SavedRootFolderMeta =>
          Boolean(m && typeof m.id === 'string' && typeof m.name === 'string'),
      )
      .slice(0, MAX_SAVED_ROOT_FOLDERS);
    const hydrated = await Promise.all(
      sliced.map(async (m): Promise<SavedRootFolder> => {
        const handle = await readSavedRootFolderHandle(m.id);
        return {
          id: m.id,
          name: handle?.name || m.name || 'Local Folder',
          handle,
          lastUsedAt: typeof m.lastUsedAt === 'number' ? m.lastUsedAt : 0,
        };
      }),
    );
    return hydrated;
  }

  // 2. Seamless migration from legacy single-array format ('saved-root-folders')
  try {
    const legacyList = await idbGet<Array<Partial<SavedRootFolder>>>(
      STORE_HANDLES,
      SAVED_ROOTS_LEGACY_KEY,
    );
    if (Array.isArray(legacyList) && legacyList.length > 0) {
      const migrated: SavedRootFolder[] = [];
      for (const raw of legacyList.slice(0, MAX_SAVED_ROOT_FOLDERS)) {
        if (!raw || typeof raw.id !== 'string') continue;
        const validHandle = isValidDirHandle(raw.handle) ? raw.handle : null;
        const entry: SavedRootFolder = {
          id: raw.id,
          name: validHandle?.name || (typeof raw.name === 'string' && raw.name) || 'Local Folder',
          handle: validHandle,
          lastUsedAt: typeof raw.lastUsedAt === 'number' ? raw.lastUsedAt : Date.now(),
        };
        if (validHandle) {
          try {
            await idbPut(STORE_HANDLES, validHandle, rootDirKey(entry.id));
          } catch {
            // Keep metadata even if an individual legacy handle cannot be re-cloned
            entry.handle = null;
          }
        }
        migrated.push(entry);
      }
      await idbPut(STORE_META, toMetaList(migrated), SAVED_ROOTS_META_KEY);
      try {
        await idbDelete(STORE_HANDLES, SAVED_ROOTS_LEGACY_KEY);
      } catch {
        // Non-critical cleanup
      }
      return migrated;
    }
  } catch {
    // If legacy array itself cannot be read/cloned, fall through to single-handle migration
  }

  // 3. Seamless migration from legacy single handle ('local-root-dir')
  const legacy = await getSavedRootHandle();
  if (legacy) {
    const migrated: SavedRootFolder[] = [
      {
        id: `root-legacy-${Date.now().toString(36)}`,
        name: legacy.name || 'Local Folder',
        handle: legacy,
        lastUsedAt: Date.now(),
      },
    ];
    await idbPut(STORE_HANDLES, legacy, rootDirKey(migrated[0].id));
    await idbPut(STORE_META, toMetaList(migrated), SAVED_ROOTS_META_KEY);
    await idbPut(STORE_META, migrated[0].id, ACTIVE_ROOT_ID_KEY);
    return migrated;
  }

  return [];
}

async function mirrorActiveRootHandle(handle: FileSystemDirectoryHandle): Promise<void> {
  try {
    await saveRootHandle(handle);
  } catch {
    // Legacy single-handle mirror is best-effort; per-entry handle is primary
  }
}

export async function getSavedRootHandle(): Promise<FileSystemDirectoryHandle | null> {
  try {
    const handle = await idbGet<FileSystemDirectoryHandle>(STORE_HANDLES, ROOT_HANDLE_KEY);
    return isValidDirHandle(handle) ? handle : null;
  } catch {
    return null;
  }
}

export async function saveRootHandle(handle: FileSystemDirectoryHandle): Promise<void> {
  await idbPut(STORE_HANDLES, handle, ROOT_HANDLE_KEY);
}

export async function clearSavedRootHandle(): Promise<void> {
  try {
    await idbDelete(STORE_HANDLES, ROOT_HANDLE_KEY);
  } catch {
    // Non-critical
  }
  try {
    await idbDelete(STORE_META, ACTIVE_ROOT_ID_KEY);
  } catch {
    // Non-critical
  }
}

export async function getActiveRootFolderId(): Promise<string | null> {
  try {
    const id = await idbGet<string>(STORE_META, ACTIVE_ROOT_ID_KEY);
    return id || null;
  } catch {
    return null;
  }
}

export async function getSavedRootFolders(): Promise<SavedRootFolder[]> {
  try {
    return await runRootStorageSerialized(() => readSavedRootFoldersUnsafe());
  } catch {
    return [];
  }
}

async function isSameDirHandle(
  a: FileSystemDirectoryHandle | null,
  b: FileSystemDirectoryHandle | null,
): Promise<boolean> {
  if (!a || !b) return false;
  try {
    if (typeof a.isSameEntry === 'function') {
      return await a.isSameEntry(b);
    }
  } catch {
    // Ignore permission/clone errors when comparing handles
  }
  return false;
}

export async function upsertSavedRootFolder(
  handle: FileSystemDirectoryHandle,
): Promise<
  | { status: 'saved'; folders: SavedRootFolder[]; active: SavedRootFolder; isExisting: boolean }
  | { status: 'limit-reached'; folders: SavedRootFolder[] }
> {
  return runRootStorageSerialized(async () => {
    // Do NOT silently swallow read errors here — throwing avoids wiping existing folders
    const existing = await readSavedRootFoldersUnsafe();
    const now = Date.now();
    for (let i = 0; i < existing.length; i++) {
      if (await isSameDirHandle(existing[i].handle, handle)) {
        const updatedEntry: SavedRootFolder = {
          ...existing[i],
          name: handle.name || existing[i].name,
          handle,
          lastUsedAt: now,
        };
        const next = existing.map((f, idx) => (idx === i ? updatedEntry : f));
        await idbPut(STORE_HANDLES, handle, rootDirKey(updatedEntry.id));
        await idbPut(STORE_META, toMetaList(next), SAVED_ROOTS_META_KEY);
        await idbPut(STORE_META, updatedEntry.id, ACTIVE_ROOT_ID_KEY);
        await mirrorActiveRootHandle(handle);
        return { status: 'saved', folders: next, active: updatedEntry, isExisting: true };
      }
    }

    if (existing.length >= MAX_SAVED_ROOT_FOLDERS) {
      return { status: 'limit-reached', folders: existing };
    }

    const created: SavedRootFolder = {
      id: `root-${now.toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
      name: handle.name || 'Local Folder',
      handle,
      lastUsedAt: now,
    };
    const next = [...existing, created];
    await idbPut(STORE_HANDLES, handle, rootDirKey(created.id));
    await idbPut(STORE_META, toMetaList(next), SAVED_ROOTS_META_KEY);
    await idbPut(STORE_META, created.id, ACTIVE_ROOT_ID_KEY);
    await mirrorActiveRootHandle(handle);
    return { status: 'saved', folders: next, active: created, isExisting: false };
  });
}

export async function rebindSavedRootFolder(
  id: string,
  handle: FileSystemDirectoryHandle,
): Promise<{ folders: SavedRootFolder[]; active: SavedRootFolder }> {
  return runRootStorageSerialized(async () => {
    const existing = await readSavedRootFoldersUnsafe();
    const now = Date.now();
    const found = existing.find((f) => f.id === id);
    let active: SavedRootFolder;
    let next: SavedRootFolder[];
    if (found) {
      active = { ...found, name: handle.name || found.name, handle, lastUsedAt: now };
      next = existing.map((f) => (f.id === id ? active : f));
    } else {
      active = { id, name: handle.name || 'Local Folder', handle, lastUsedAt: now };
      next = [...existing, active].slice(0, MAX_SAVED_ROOT_FOLDERS);
    }
    await idbPut(STORE_HANDLES, handle, rootDirKey(active.id));
    await idbPut(STORE_META, toMetaList(next), SAVED_ROOTS_META_KEY);
    await idbPut(STORE_META, active.id, ACTIVE_ROOT_ID_KEY);
    await mirrorActiveRootHandle(handle);
    return { folders: next, active };
  });
}

export async function setActiveRootFolder(folder: SavedRootFolder): Promise<SavedRootFolder[]> {
  return runRootStorageSerialized(async () => {
    const existing = await readSavedRootFoldersUnsafe();
    const now = Date.now();
    const next = existing.map((f) =>
      f.id === folder.id
        ? {
            ...f,
            name: folder.handle?.name || f.name,
            handle: folder.handle ?? f.handle,
            lastUsedAt: now,
          }
        : f,
    );
    if (folder.handle) {
      await idbPut(STORE_HANDLES, folder.handle, rootDirKey(folder.id));
      await mirrorActiveRootHandle(folder.handle);
    }
    await idbPut(STORE_META, toMetaList(next), SAVED_ROOTS_META_KEY);
    await idbPut(STORE_META, folder.id, ACTIVE_ROOT_ID_KEY);
    return next;
  });
}

export async function removeSavedRootFolder(id: string): Promise<SavedRootFolder[]> {
  return runRootStorageSerialized(async () => {
    const existing = await readSavedRootFoldersUnsafe();
    const next = existing.filter((f) => f.id !== id);
    // Write explicit metadata array (even if []) so legacy migration never resurrects deleted roots
    await idbPut(STORE_META, toMetaList(next), SAVED_ROOTS_META_KEY);
    try {
      await idbDelete(STORE_HANDLES, rootDirKey(id));
    } catch {
      // Non-critical cleanup
    }
    try {
      await idbDelete(STORE_HANDLES, SAVED_ROOTS_LEGACY_KEY);
    } catch {
      // Non-critical cleanup
    }
    const activeId = await getActiveRootFolderId();
    if (activeId === id) {
      await clearSavedRootHandle();
    }
    return next;
  });
}

export async function queryDirPermission(handle: FileSystemDirectoryHandle): Promise<PermissionState> {
  const ext = handle as FSDirectoryHandleExtended;
  if (!ext.queryPermission) return 'granted';
  try {
    return await ext.queryPermission({ mode: 'readwrite' });
  } catch {
    return 'prompt';
  }
}

export async function requestDirPermission(handle: FileSystemDirectoryHandle): Promise<PermissionState> {
  const ext = handle as FSDirectoryHandleExtended;
  if (!ext.requestPermission) return 'granted';
  try {
    return await ext.requestPermission({ mode: 'readwrite' });
  } catch {
    return 'denied';
  }
}

export async function pickLocalRootDirectory(): Promise<FileSystemDirectoryHandle> {
  const picker = (window as unknown as {
    showDirectoryPicker: (opts?: { mode?: 'read' | 'readwrite'; id?: string }) => Promise<FileSystemDirectoryHandle>;
  }).showDirectoryPicker;
  const handle = await picker({ mode: 'readwrite', id: 'ledgergrid-root' });
  return handle;
}

export async function saveLastOpenedPath(backend: StorageBackend, path: string): Promise<void> {
  try {
    await idbPut(STORE_META, { backend, path }, LAST_OPENED_KEY);
  } catch {
    // Non-critical
  }
}

export async function getLastOpenedPath(): Promise<{ backend: StorageBackend; path: string } | null> {
  try {
    const val = await idbGet<{ backend: StorageBackend; path: string }>(STORE_META, LAST_OPENED_KEY);
    return val || null;
  } catch {
    return null;
  }
}

export async function clearLastOpenedPath(): Promise<void> {
  try {
    await idbDelete(STORE_META, LAST_OPENED_KEY);
  } catch {
    // Non-critical
  }
}

// --- Local File System Access API Helpers ---

async function resolveDirHandle(
  root: FileSystemDirectoryHandle,
  dirPath: string,
  create = false,
): Promise<FileSystemDirectoryHandle> {
  const parts = normalizePath(dirPath).split('/').filter(Boolean);
  let cur = root;
  for (const part of parts) {
    cur = await cur.getDirectoryHandle(part, { create });
  }
  return cur;
}

async function resolveFileHandle(
  root: FileSystemDirectoryHandle,
  filePath: string,
  create = false,
): Promise<FileSystemFileHandle> {
  const dir = parentDirOf(filePath);
  const name = baseNameOf(filePath);
  const parent = await resolveDirHandle(root, dir, create);
  return parent.getFileHandle(name, { create });
}

async function copyEntryRecursive(
  srcHandle: FileSystemHandle,
  destParent: FileSystemDirectoryHandle,
  newName: string,
): Promise<void> {
  if (srcHandle.kind === 'file') {
    const file = await (srcHandle as FileSystemFileHandle).getFile();
    const target = await destParent.getFileHandle(newName, { create: true });
    const writable = await target.createWritable();
    await writable.write(file);
    await writable.close();
  } else {
    const destDir = await destParent.getDirectoryHandle(newName, { create: true });
    const srcDir = srcHandle as FSDirectoryHandleExtended;
    for await (const child of srcDir.values()) {
      await copyEntryRecursive(child, destDir, child.name);
    }
  }
}

export async function listLocalTree(
  root: FileSystemDirectoryHandle,
  relPath = '',
  depth = 0,
): Promise<WorkspaceEntry[]> {
  if (depth > 8) return [];
  const dir = (await resolveDirHandle(root, relPath)) as FSDirectoryHandleExtended;
  const items: WorkspaceEntry[] = [];

  for await (const entry of dir.values()) {
    // Skip hidden dot-files / system files like .DS_Store
    if (entry.name.startsWith('.')) continue;
    const entryPath = joinPath(relPath, entry.name);
    if (entry.kind === 'directory') {
      const children = await listLocalTree(root, entryPath, depth + 1);
      items.push({
        name: entry.name,
        path: entryPath,
        type: 'directory',
        children,
      });
    } else {
      let size = 0;
      let lastModified = 0;
      try {
        const f = await (entry as FileSystemFileHandle).getFile();
        size = f.size;
        lastModified = f.lastModified;
      } catch {
        // Ignore unreadable metadata
      }
      items.push({
        name: entry.name,
        path: entryPath,
        type: 'file',
        size,
        lastModified,
        kind: classifyFileKind(entry.name),
      });
    }
  }

  return sortEntries(items);
}

// --- Browser Workspace (IndexedDB Virtual File System) ---

const LEGACY_STARTER_PATHS = new Set([
  'Monthly Budget.lgrid.json',
  'Templates',
  'Templates/Project Tracker.csv',
]);

let starterSeedPromise: Promise<void> | null = null;

async function buildStarterSqliteBytes(
  dbFileName: string,
  dbPath: string,
  initSql: string,
): Promise<Uint8Array | null> {
  let session: SqliteSession | null = null;
  try {
    session = await SqliteSession.createEmpty(dbFileName, dbPath);
    session.runQuery(initSql);
    session.setFieldDropdown('status', {
      enabled: true,
      options: ['Fulfilled', 'Shipped', 'Processing', 'Refunded'],
    });
    session.setFieldDropdown('region', {
      enabled: true,
      options: ['North', 'South', 'East', 'West'],
    });
    session.setFieldDropdown('segment', {
      enabled: true,
      options: ['Enterprise', 'SMB', 'Consumer'],
    });
    session.setFieldDropdown('category', {
      enabled: true,
      options: ['Hardware', 'Software', 'Services', 'Accessories'],
    });
    const rawBytes = session.exportBytes();
    const copy = new Uint8Array(rawBytes.byteLength);
    copy.set(rawBytes);
    return copy;
  } catch (err) {
    console.warn('Could not seed starter SQLite database:', err);
    return null;
  } finally {
    session?.close();
  }
}

async function runSeedBrowserWorkspaceIfEmpty(): Promise<void> {
  const starterVersion = await idbGet<number>(STORE_META, VFS_STARTER_VERSION_KEY);
  if (starterVersion === STARTER_VERSION) return;

  const sample = await import('../spreadsheet/sampleData');
  const existing = await idbGetAll<VfsRecord>(STORE_VFS);
  const existingPaths = new Set(existing.map((r) => r.path));
  const onlyLegacyDefaults =
    existing.length > 0 && existing.every((r) => LEGACY_STARTER_PATHS.has(r.path));

  // Replace the old v1 starter materials cleanly when no custom user files exist
  if (onlyLegacyDefaults) {
    for (const r of existing) {
      await idbDelete(STORE_VFS, r.path);
    }
    existingPaths.clear();
  }

  const now = Date.now();
  // Only skip paths that already exist if the user has custom files of their own
  const shouldWrite = (filePath: string) => onlyLegacyDefaults || !existingPaths.has(filePath);
  const needsDb = shouldWrite(sample.STARTER_DB_PATH);
  const dbBytes = needsDb
    ? await buildStarterSqliteBytes(
        sample.STARTER_DB_FILE_NAME,
        sample.STARTER_DB_PATH,
        sample.STARTER_DB_INIT_SQL,
      )
    : null;

  if (dbBytes && needsDb) {
    const buffer = new ArrayBuffer(dbBytes.byteLength);
    new Uint8Array(buffer).set(dbBytes);
    await putVfsFileWithParents({
      path: sample.STARTER_DB_PATH,
      type: 'file',
      binary: buffer,
      size: buffer.byteLength,
      lastModified: now,
    });
  }

  if (shouldWrite(sample.STARTER_SALES_SQL_PATH)) {
    await putVfsFileWithParents({
      path: sample.STARTER_SALES_SQL_PATH,
      type: 'file',
      content: sample.STARTER_SALES_SQL,
      size: sample.STARTER_SALES_SQL.length,
      lastModified: now,
    });
  }

  if (shouldWrite(sample.STARTER_REGIONAL_SQL_PATH)) {
    await putVfsFileWithParents({
      path: sample.STARTER_REGIONAL_SQL_PATH,
      type: 'file',
      content: sample.STARTER_REGIONAL_SQL,
      size: sample.STARTER_REGIONAL_SQL.length,
      lastModified: now,
    });
  }

  if (shouldWrite(sample.STARTER_WORKBOOK_PATH)) {
    const workbookContent = JSON.stringify(sample.createStarterTutorialWorkbook(), null, 2);
    await putVfsFileWithParents({
      path: sample.STARTER_WORKBOOK_PATH,
      type: 'file',
      content: workbookContent,
      size: workbookContent.length,
      lastModified: now,
    });
  }

  if (shouldWrite(sample.STARTER_CSV_PATH)) {
    await putVfsFileWithParents({
      path: sample.STARTER_CSV_PATH,
      type: 'file',
      content: sample.SAMPLE_PROJECT_TRACKER_CSV,
      size: sample.SAMPLE_PROJECT_TRACKER_CSV.length,
      lastModified: now,
    });
  }

  await idbPut<boolean>(STORE_META, true, VFS_SEEDED_KEY);
  // Only stamp the starter version if the starter DB is present so a transient WASM error retries later.
  if (!needsDb || dbBytes) {
    await idbPut<number>(STORE_META, STARTER_VERSION, VFS_STARTER_VERSION_KEY);
  }
}

async function seedBrowserWorkspaceIfEmpty(): Promise<void> {
  if (!starterSeedPromise) {
    starterSeedPromise = runSeedBrowserWorkspaceIfEmpty().finally(() => {
      starterSeedPromise = null;
    });
  }
  return starterSeedPromise;
}

function buildTreeFromVfs(records: VfsRecord[]): WorkspaceEntry[] {
  const root: WorkspaceEntry[] = [];
  const dirMap = new Map<string, WorkspaceEntry>();

  const ensureDir = (dirPath: string): WorkspaceEntry => {
    const clean = normalizePath(dirPath);
    if (dirMap.has(clean)) return dirMap.get(clean)!;
    const node: WorkspaceEntry = {
      name: baseNameOf(clean),
      path: clean,
      type: 'directory',
      children: [],
    };
    dirMap.set(clean, node);
    const parent = parentDirOf(clean);
    if (parent) {
      ensureDir(parent).children!.push(node);
    } else {
      root.push(node);
    }
    return node;
  };

  for (const r of records) {
    if (r.type === 'directory') {
      ensureDir(r.path);
    }
  }
  for (const r of records) {
    if (r.type === 'file') {
      const parent = parentDirOf(r.path);
      const node: WorkspaceEntry = {
        name: baseNameOf(r.path),
        path: r.path,
        type: 'file',
        size: r.size ?? r.binary?.byteLength ?? (r.content?.length || 0),
        lastModified: r.lastModified,
        kind: classifyFileKind(baseNameOf(r.path)),
      };
      if (parent) {
        ensureDir(parent).children!.push(node);
      } else {
        root.push(node);
      }
    }
  }

  const sortRec = (list: WorkspaceEntry[]): WorkspaceEntry[] =>
    sortEntries(list).map((e) =>
      e.type === 'directory' ? { ...e, children: sortRec(e.children || []) } : e,
    );

  return sortRec(root);
}

// --- Unified Workspace Operations ---

export async function listWorkspaceTree(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
): Promise<WorkspaceEntry[]> {
  if (backend === 'local' && localRoot) {
    return listLocalTree(localRoot);
  }
  await seedBrowserWorkspaceIfEmpty();
  const records = await idbGetAll<VfsRecord>(STORE_VFS);
  return buildTreeFromVfs(records);
}

export async function readWorkspaceFile(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  filePath: string,
): Promise<string> {
  const clean = normalizePath(filePath);
  if (backend === 'local' && localRoot) {
    const handle = await resolveFileHandle(localRoot, clean, false);
    const file = await handle.getFile();
    return file.text();
  }
  const rec = await idbGet<VfsRecord>(STORE_VFS, clean);
  if (!rec || rec.type !== 'file') throw new Error(`File not found: ${clean}`);
  return rec.content ?? '';
}

export async function readWorkspaceFileBinary(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  filePath: string,
): Promise<ArrayBuffer> {
  const clean = normalizePath(filePath);
  if (backend === 'local' && localRoot) {
    const handle = await resolveFileHandle(localRoot, clean, false);
    const file = await handle.getFile();
    return file.arrayBuffer();
  }
  const rec = await idbGet<VfsRecord>(STORE_VFS, clean);
  if (!rec || rec.type !== 'file') throw new Error(`File not found: ${clean}`);
  if (rec.binary instanceof ArrayBuffer) {
    return rec.binary.slice(0);
  }
  if (ArrayBuffer.isView(rec.binary)) {
    const view = rec.binary as ArrayBufferView;
    const copy = new Uint8Array(view.byteLength);
    copy.set(new Uint8Array(view.buffer, view.byteOffset, view.byteLength));
    return copy.buffer;
  }
  const encoded = new TextEncoder().encode(rec.content ?? '');
  return encoded.buffer;
}

async function putVfsFileWithParents(record: VfsRecord): Promise<void> {
  const parent = parentDirOf(record.path);
  const parentPaths: string[] = [];
  if (parent) {
    let acc = '';
    for (const part of parent.split('/')) {
      acc = joinPath(acc, part);
      parentPaths.push(acc);
    }
  }
  const now = record.lastModified;
  await runIdbOp(
    (db) =>
      new Promise<void>((resolve, reject) => {
        const tx = db.transaction(STORE_VFS, 'readwrite');
        const os = tx.objectStore(STORE_VFS);
        for (const dirPath of parentPaths) {
          const checkReq = os.getKey(dirPath);
          checkReq.onsuccess = () => {
            if (checkReq.result === undefined) {
              os.put({
                path: dirPath,
                type: 'directory',
                lastModified: now,
              } satisfies VfsRecord);
            }
          };
          checkReq.onerror = () => reject(checkReq.error);
        }
        os.put(record);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error ?? new Error('IndexedDB write aborted'));
      }),
  );
}

export async function writeWorkspaceFileBinary(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  filePath: string,
  bytes: Uint8Array,
): Promise<void> {
  const clean = normalizePath(filePath);
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);

  if (backend === 'local' && localRoot) {
    const handle = await resolveFileHandle(localRoot, clean, true);
    const writable = await handle.createWritable();
    await writable.write(buffer);
    await writable.close();
    return;
  }

  await putVfsFileWithParents({
    path: clean,
    type: 'file',
    binary: buffer,
    size: buffer.byteLength,
    lastModified: Date.now(),
  });
}

export async function writeWorkspaceFile(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  filePath: string,
  content: string,
): Promise<void> {
  const clean = normalizePath(filePath);
  if (backend === 'local' && localRoot) {
    const handle = await resolveFileHandle(localRoot, clean, true);
    const writable = await handle.createWritable();
    await writable.write(content);
    await writable.close();
    return;
  }
  await putVfsFileWithParents({
    path: clean,
    type: 'file',
    content,
    size: content.length,
    lastModified: Date.now(),
  });
}

export async function createWorkspaceFolder(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  folderPath: string,
): Promise<void> {
  const clean = normalizePath(folderPath);
  if (!clean) throw new Error('Folder name cannot be empty.');
  if (backend === 'local' && localRoot) {
    await resolveDirHandle(localRoot, clean, true);
    return;
  }
  await idbPut<VfsRecord>(STORE_VFS, {
    path: clean,
    type: 'directory',
    lastModified: Date.now(),
  });
}

export async function createWorkspaceSpreadsheet(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  parentDir: string,
  rawName: string,
  fileType: 'workbook' | 'csv',
): Promise<string> {
  const trimmed = rawName.trim().replace(/[\\/:*?"<>|]/g, '-');
  if (!trimmed) throw new Error('File name cannot be empty.');
  const ext = fileType === 'workbook' ? '.lgrid.json' : '.csv';
  const name = trimmed.toLowerCase().endsWith(ext)
    ? trimmed
    : trimmed.toLowerCase().endsWith('.json') && fileType === 'workbook'
      ? trimmed
      : `${trimmed}${ext}`;
  const fullPath = joinPath(parentDir, name);
  const content =
    fileType === 'workbook'
      ? JSON.stringify(createEmptyWorkbook('Sheet 1'), null, 2)
      : 'Item,Quantity,Unit Price,Total\r\n';
  await writeWorkspaceFile(backend, localRoot, fullPath, content);
  return fullPath;
}

export async function createWorkspaceSqliteFile(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  parentDir: string,
  rawName: string,
  initialBytes: Uint8Array,
): Promise<string> {
  const trimmed = rawName.trim().replace(/[\\/:*?"<>|]/g, '-');
  if (!trimmed) throw new Error('Database file name cannot be empty.');
  const lower = trimmed.toLowerCase();
  const hasSqliteExt =
    lower.endsWith('.db') ||
    lower.endsWith('.sqlite') ||
    lower.endsWith('.sqlite3') ||
    lower.endsWith('.s3db');
  const name = hasSqliteExt ? trimmed : `${trimmed}.db`;
  const fullPath = joinPath(parentDir, name);
  await writeWorkspaceFileBinary(backend, localRoot, fullPath, initialBytes);
  return fullPath;
}

export async function createWorkspaceSqlFile(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  parentDir: string,
  rawName: string,
  initialContent = '-- SQLite Query\nSELECT\n  *\nFROM sqlite_master\nWHERE type IN (\'table\', \'view\')\n  AND name NOT LIKE \'sqlite_%\';\n',
): Promise<string> {
  const trimmed = rawName.trim().replace(/[\\/:*?"<>|]/g, '-');
  if (!trimmed) throw new Error('SQL file name cannot be empty.');
  const name = trimmed.toLowerCase().endsWith('.sql') ? trimmed : `${trimmed}.sql`;
  const fullPath = joinPath(parentDir, name);
  await writeWorkspaceFile(backend, localRoot, fullPath, initialContent);
  return fullPath;
}

export async function deleteWorkspaceEntry(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  entryPath: string,
  entryType?: 'file' | 'directory',
): Promise<void> {
  const clean = normalizePath(entryPath);
  if (!clean) throw new Error('Invalid file path.');

  if (backend === 'local' && localRoot) {
    const perm = await queryDirPermission(localRoot);
    if (perm !== 'granted') {
      const requested = await requestDirPermission(localRoot);
      if (requested !== 'granted') {
        throw new Error('Write permission is required to delete files from this folder.');
      }
    }
    const parent = await resolveDirHandle(localRoot, parentDirOf(clean));
    const name = baseNameOf(clean);
    if (entryType === 'directory') {
      await parent.removeEntry(name, { recursive: true });
    } else if (entryType === 'file') {
      await parent.removeEntry(name);
    } else {
      await parent.removeEntry(name, { recursive: true });
    }
    return;
  }

  // Delete entry (and any nested children for directories) atomically in one IDB transaction
  await runIdbOp(
    (db) =>
      new Promise<void>((resolve, reject) => {
        const tx = db.transaction(STORE_VFS, 'readwrite');
        const os = tx.objectStore(STORE_VFS);
        const req = os.getAllKeys();
        req.onsuccess = () => {
          const keys = (req.result as string[]) || [];
          for (const key of keys) {
            if (key === clean || key.startsWith(`${clean}/`)) {
              os.delete(key);
            }
          }
        };
        req.onerror = () => reject(req.error);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error ?? new Error('IndexedDB delete aborted'));
      }),
  );
}

export async function moveWorkspaceEntry(
  backend: StorageBackend,
  localRoot: FileSystemDirectoryHandle | null,
  srcPath: string,
  destDirPath: string,
  newName?: string,
): Promise<string> {
  const cleanSrc = normalizePath(srcPath);
  const cleanDestDir = normalizePath(destDirPath);
  const finalName = (newName || baseNameOf(cleanSrc)).trim().replace(/[\\/:*?"<>|]/g, '-');
  if (!finalName) throw new Error('Name cannot be empty.');
  const destPath = joinPath(cleanDestDir, finalName);

  if (cleanSrc === destPath) return destPath;
  if (destPath.startsWith(`${cleanSrc}/`)) {
    throw new Error('Cannot move a folder into itself.');
  }

  if (backend === 'local' && localRoot) {
    const srcParent = await resolveDirHandle(localRoot, parentDirOf(cleanSrc));
    const destParent = await resolveDirHandle(localRoot, cleanDestDir, true);
    const srcName = baseNameOf(cleanSrc);

    let srcHandle: FileSystemHandle;
    try {
      srcHandle = await srcParent.getFileHandle(srcName);
    } catch {
      srcHandle = await srcParent.getDirectoryHandle(srcName);
    }

    const movable = srcHandle as FSHandleWithPerm;
    if (typeof movable.move === 'function') {
      try {
        await movable.move(destParent, finalName);
        return destPath;
      } catch {
        // Fall back to copy + remove if native move() fails on platform/folder
      }
    }

    await copyEntryRecursive(srcHandle, destParent, finalName);
    await srcParent.removeEntry(srcName, { recursive: true });
    return destPath;
  }

  // Virtual browser filesystem move — atomic single IDB transaction
  const prefix = `${cleanSrc}/`;
  const now = Date.now();
  await runIdbOp(
    (db) =>
      new Promise<void>((resolve, reject) => {
        const tx = db.transaction(STORE_VFS, 'readwrite');
        const os = tx.objectStore(STORE_VFS);
        const req = os.getAll();
        req.onsuccess = () => {
          const all = (req.result as VfsRecord[]) || [];
          const toMove = all.filter((r) => r.path === cleanSrc || r.path.startsWith(prefix));
          if (toMove.length === 0) {
            reject(new Error('Item not found.'));
            return;
          }
          for (const r of toMove) {
            const updatedPath =
              r.path === cleanSrc ? destPath : `${destPath}/${r.path.slice(prefix.length)}`;
            os.delete(r.path);
            os.put({
              ...r,
              path: updatedPath,
              lastModified: now,
            });
          }
        };
        req.onerror = () => reject(req.error);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error ?? new Error('IndexedDB move aborted'));
      }),
  );
  return destPath;
}

export function collectAllFolders(entries: WorkspaceEntry[]): { path: string; label: string; depth: number }[] {
  const result: { path: string; label: string; depth: number }[] = [
    { path: '', label: 'Root folder', depth: 0 },
  ];
  const walk = (items: WorkspaceEntry[], depth: number) => {
    for (const item of items) {
      if (item.type === 'directory') {
        result.push({ path: item.path, label: item.name, depth });
        if (item.children) walk(item.children, depth + 1);
      }
    }
  };
  walk(entries, 1);
  return result;
}
