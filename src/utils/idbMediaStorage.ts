const MEDIA_IDB_NAME = 'tokutei_crm_media_idb';
const MEDIA_IDB_VERSION = 1;
const MEDIA_IDB_STORE = 'residence_card_media';

export const MAX_IMAGE_TARGET_BYTES = 148 * 1024; // Keep compressed JPEG under 150KB per image

export interface StoredResidenceCardMedia {
  recordId: string;
  frontDataUrl?: string;
  backDataUrl?: string;
  updatedAt: string;
}

const isIndexedDbSupported = (): boolean =>
  typeof window !== 'undefined' && typeof window.indexedDB !== 'undefined';

function openMediaDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (!isIndexedDbSupported()) {
      reject(new Error('IndexedDB unavailable'));
      return;
    }
    const req = window.indexedDB.open(MEDIA_IDB_NAME, MEDIA_IDB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(MEDIA_IDB_STORE)) {
        db.createObjectStore(MEDIA_IDB_STORE, { keyPath: 'recordId' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Failed to open media IDB'));
  });
}

function approxDataUrlBytes(dataUrl: string): number {
  const commaIdx = dataUrl.indexOf(',');
  const b64 = commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : dataUrl;
  return Math.floor((b64.length * 3) / 4);
}

function readFileAsDataUrl(file: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(reader.error || new Error('Failed to read image file'));
    reader.readAsDataURL(file);
  });
}

function loadHtmlImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Image decode error'));
    img.src = src;
  });
}

/**
 * Compresses any uploaded image File/Blob client-side via <canvas> into JPEG <= 150KB.
 * Non-image files (e.g. PDF) return null cleanly without throwing.
 */
export async function compressImageFileUnderLimit(
  file: File,
  maxBytes = MAX_IMAGE_TARGET_BYTES
): Promise<string | null> {
  if (!file || (!file.type.startsWith('image/') && !/\.(png|jpe?g|webp|bmp|gif|heic)$/i.test(file.name))) {
    return null;
  }
  if (typeof document === 'undefined') return null;

  try {
    const rawDataUrl = await readFileAsDataUrl(file);
    if (!rawDataUrl) return null;
    if (file.type === 'image/jpeg' && approxDataUrlBytes(rawDataUrl) <= maxBytes) {
      return rawDataUrl;
    }

    const img = await loadHtmlImage(rawDataUrl);
    let maxSide = 1400;
    let bestDataUrl = rawDataUrl;

    for (let scaleAttempt = 0; scaleAttempt < 5; scaleAttempt += 1) {
      const ratio = Math.min(1, maxSide / Math.max(img.width || 1, img.height || 1));
      const w = Math.max(120, Math.round((img.width || 1000) * ratio));
      const h = Math.max(120, Math.round((img.height || 700) * ratio));

      const canvas = document.createElement('canvas');
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext('2d');
      if (!ctx) return null;

      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(img, 0, 0, w, h);

      for (const quality of [0.82, 0.7, 0.58, 0.45, 0.34]) {
        const candidate = canvas.toDataURL('image/jpeg', quality);
        bestDataUrl = candidate;
        if (approxDataUrlBytes(candidate) <= maxBytes) {
          return candidate;
        }
      }
      maxSide = Math.round(maxSide * 0.72);
    }

    return bestDataUrl;
  } catch {
    return null;
  }
}

export async function loadResidenceCardMedia(
  recordId: string
): Promise<StoredResidenceCardMedia | null> {
  if (!recordId || !isIndexedDbSupported()) return null;
  let db: IDBDatabase | null = null;
  try {
    db = await openMediaDb();
    return await new Promise<StoredResidenceCardMedia | null>((resolve) => {
      const tx = db!.transaction(MEDIA_IDB_STORE, 'readonly');
      const req = tx.objectStore(MEDIA_IDB_STORE).get(recordId);
      req.onsuccess = () => {
        const res = req.result as StoredResidenceCardMedia | undefined;
        resolve(res || null);
      };
      req.onerror = () => resolve(null);
    });
  } catch {
    return null;
  } finally {
    if (db) db.close();
  }
}

export async function saveResidenceCardMediaSide(
  recordId: string,
  side: 'front' | 'back',
  dataUrl: string
): Promise<void> {
  if (!recordId || !dataUrl || !isIndexedDbSupported()) return;
  const existing = await loadResidenceCardMedia(recordId);
  const next: StoredResidenceCardMedia = {
    recordId,
    frontDataUrl: side === 'front' ? dataUrl : existing?.frontDataUrl,
    backDataUrl: side === 'back' ? dataUrl : existing?.backDataUrl,
    updatedAt: new Date().toISOString(),
  };

  let db: IDBDatabase | null = null;
  try {
    db = await openMediaDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db!.transaction(MEDIA_IDB_STORE, 'readwrite');
      tx.objectStore(MEDIA_IDB_STORE).put(next);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error || new Error('Failed to write card media'));
    });
  } finally {
    if (db) db.close();
  }
}

export async function deleteResidenceCardMedia(recordId: string): Promise<void> {
  if (!recordId || !isIndexedDbSupported()) return;
  let db: IDBDatabase | null = null;
  try {
    db = await openMediaDb();
    await new Promise<void>((resolve) => {
      const tx = db!.transaction(MEDIA_IDB_STORE, 'readwrite');
      tx.objectStore(MEDIA_IDB_STORE).delete(recordId);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    });
  } catch {
    // ignore cleanup errors
  } finally {
    if (db) db.close();
  }
}

export function getLocalStorageUsageBytes(): number {
  if (typeof localStorage === 'undefined') return 0;
  let total = 0;
  try {
    for (let i = 0; i < localStorage.length; i += 1) {
      const key = localStorage.key(i);
      if (!key) continue;
      const val = localStorage.getItem(key) || '';
      total += (key.length + val.length) * 2;
    }
  } catch {
    return 0;
  }
  return total;
}

export async function saveGenericMediaDataUrl(recordId: string, dataUrl: string): Promise<void> {
  return saveResidenceCardMediaSide(recordId, 'front', dataUrl);
}

export async function loadGenericMediaDataUrl(recordId: string): Promise<string | null> {
  const res = await loadResidenceCardMedia(recordId);
  return res?.frontDataUrl || null;
}

export async function deleteGenericMediaDataUrl(recordId: string): Promise<void> {
  return deleteResidenceCardMedia(recordId);
}

