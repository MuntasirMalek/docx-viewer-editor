export interface PersistedChapter {
  id: string;
  fileName: string;
  buffer: ArrayBuffer;
  fileHandle?: FileSystemFileHandle;
  startPage: number;
  pageCount: number | null;
  dirty: boolean;
}

export type ZoomMode = 'fit' | 'fit-width' | 'manual';

export interface PersistedSessionMeta {
  activeChapterId: string;
  currentPageNum: number;
  layoutMode: 'book' | 'scroll';
  mode: 'view' | 'edit';
  zoomMode: ZoomMode;
  zoom: number;
  topbarHidden: boolean;
}

const DB_NAME = 'docx-viewer-session-v1';
const DB_VERSION = 1;
const STORE_NAME = 'session';
const CHAPTERS_KEY = 'chapters';
const META_STORAGE_KEY = 'docx-viewer-meta-v1';

function openSessionDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB is unavailable'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Failed to open IndexedDB'));
  });
}

function putValue(db: IDBDatabase, key: string, val: unknown): Promise<void> {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    store.put(val, key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error || new Error('Failed to write IndexedDB'));
  });
}

export async function savePersistedChapters(chapters: PersistedChapter[]): Promise<void> {
  try {
    const db = await openSessionDb();
    try {
      await putValue(db, CHAPTERS_KEY, chapters);
    } catch (err) {
      if ((err as DOMException)?.name === 'DataCloneError') {
        const sanitized = chapters.map(({ fileHandle: _fh, ...rest }) => rest);
        await putValue(db, CHAPTERS_KEY, sanitized);
      } else {
        throw err;
      }
    } finally {
      db.close();
    }
  } catch {
    // Ignore storage quota or private-mode restrictions
  }
}

export async function loadPersistedChapters(): Promise<PersistedChapter[] | null> {
  try {
    const db = await openSessionDb();
    try {
      return await new Promise<PersistedChapter[] | null>((resolve) => {
        const tx = db.transaction(STORE_NAME, 'readonly');
        const req = tx.objectStore(STORE_NAME).get(CHAPTERS_KEY);
        req.onsuccess = () => {
          const val = req.result;
          resolve(Array.isArray(val) && val.length > 0 ? (val as PersistedChapter[]) : null);
        };
        req.onerror = () => resolve(null);
      });
    } finally {
      db.close();
    }
  } catch {
    return null;
  }
}

export function saveSessionMeta(meta: PersistedSessionMeta): void {
  try {
    localStorage.setItem(META_STORAGE_KEY, JSON.stringify(meta));
  } catch {
    // Ignore storage errors
  }
}

export function loadSessionMeta(): PersistedSessionMeta | null {
  try {
    const raw = localStorage.getItem(META_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<PersistedSessionMeta>;
    if (!parsed || typeof parsed.activeChapterId !== 'string') return null;
    return {
      activeChapterId: parsed.activeChapterId,
      currentPageNum:
        typeof parsed.currentPageNum === 'number' && Number.isFinite(parsed.currentPageNum)
          ? parsed.currentPageNum
          : 1,
      layoutMode: parsed.layoutMode === 'scroll' ? 'scroll' : 'book',
      mode: parsed.mode === 'view' ? 'view' : 'edit',
      zoomMode:
        parsed.zoomMode === 'manual'
          ? 'manual'
          : parsed.zoomMode === 'fit-width'
            ? 'fit-width'
            : 'fit',
      zoom:
        typeof parsed.zoom === 'number' && Number.isFinite(parsed.zoom)
          ? Math.min(2.5, Math.max(0.35, parsed.zoom))
          : 1,
      topbarHidden: parsed.topbarHidden !== undefined ? Boolean(parsed.topbarHidden) : true,
    };
  } catch {
    return null;
  }
}

export async function clearPersistedSession(): Promise<void> {
  try {
    localStorage.removeItem(META_STORAGE_KEY);
  } catch {
    // Ignore storage errors
  }
  try {
    const db = await openSessionDb();
    try {
      await new Promise<void>((resolve) => {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.objectStore(STORE_NAME).delete(CHAPTERS_KEY);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      });
    } finally {
      db.close();
    }
  } catch {
    // Ignore storage errors
  }
}
