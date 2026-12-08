import type { Candidate, SavedRirekishoRecord } from '../types/crm';

export const RIREKISHO_STORE_KEY = 'tokutei_crm_rirekisho_store';

const IDB_NAME = 'tokutei_crm_cv_idb';
const IDB_VERSION = 1;
const IDB_STORE = 'candidate_cvs';

const LOCAL_STORAGE_SAFE_BYTES = 2_800_000;
const RIREKISHO_STORE_SAFE_BYTES = 2_400_000;

export interface PersistCandidatesResult {
  mode: 'localStorage' | 'indexeddb_offload' | 'error';
  byteSize: number;
  offloadedCount: number;
  errorMessage?: string;
}

const isIndexedDbAvailable = (): boolean =>
  typeof window !== 'undefined' && typeof window.indexedDB !== 'undefined';

const openCvDatabase = (): Promise<IDBDatabase> =>
  new Promise((resolve, reject) => {
    if (!isIndexedDbAvailable()) {
      reject(new Error('IndexedDB không khả dụng trên trình duyệt này.'));
      return;
    }
    const req = window.indexedDB.open(IDB_NAME, IDB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Không mở được IndexedDB.'));
  });

export const saveCandidateCvsToIdb = async (
  records: Array<{ id: string; savedRirekisho: SavedRirekishoRecord }>
): Promise<void> => {
  if (!isIndexedDbAvailable() || records.length === 0) return;
  let db: IDBDatabase | null = null;
  try {
    db = await openCvDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db!.transaction(IDB_STORE, 'readwrite');
      const store = tx.objectStore(IDB_STORE);
      records.forEach((rec) => {
        if (rec.id && rec.savedRirekisho) {
          store.put({
            id: rec.id,
            savedRirekisho: rec.savedRirekisho,
            updatedAt: rec.savedRirekisho.updatedAt || new Date().toISOString(),
          });
        }
      });
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error || new Error('Lỗi lưu CV vào IndexedDB.'));
    });
  } finally {
    if (db) db.close();
  }
};

export const loadCandidateCvsFromIdb = async (): Promise<Record<string, SavedRirekishoRecord>> => {
  if (!isIndexedDbAvailable()) return {};
  let db: IDBDatabase | null = null;
  try {
    db = await openCvDatabase();
    return await new Promise<Record<string, SavedRirekishoRecord>>((resolve) => {
      const tx = db!.transaction(IDB_STORE, 'readonly');
      const store = tx.objectStore(IDB_STORE);
      const req = store.getAll();
      req.onsuccess = () => {
        const result: Record<string, SavedRirekishoRecord> = {};
        const items = Array.isArray(req.result) ? req.result : [];
        items.forEach((entry: { id?: string; savedRirekisho?: SavedRirekishoRecord }) => {
          if (entry && entry.id && entry.savedRirekisho) {
            result[entry.id] = entry.savedRirekisho;
          }
        });
        resolve(result);
      };
      req.onerror = () => resolve({});
    });
  } catch {
    return {};
  } finally {
    if (db) db.close();
  }
};

export const compressBase64ImageStringIfHeavy = async (
  dataUrl: string,
  maxBytes = 90_000
): Promise<string> => {
  if (!dataUrl || !dataUrl.startsWith('data:image/') || dataUrl.length <= maxBytes) {
    return dataUrl;
  }
  if (typeof window === 'undefined' || typeof document === 'undefined') {
    return dataUrl;
  }

  return await new Promise<string>((resolve) => {
    const img = new Image();
    img.onload = () => {
      try {
        const maxSide = 360;
        const scale = Math.min(1, maxSide / Math.max(img.width || 1, img.height || 1));
        const width = Math.max(1, Math.round(img.width * scale));
        const height = Math.max(1, Math.round(img.height * scale));
        const canvas = document.createElement('canvas');
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve(dataUrl);
          return;
        }
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, width, height);
        ctx.drawImage(img, 0, 0, width, height);
        const compressed = canvas.toDataURL('image/jpeg', 0.72);
        resolve(compressed.length < dataUrl.length ? compressed : dataUrl);
      } catch {
        resolve(dataUrl);
      }
    };
    img.onerror = () => resolve(dataUrl);
    img.src = dataUrl;
  });
};

export const compressSavedRirekishoInCandidates = async (
  list: Candidate[]
): Promise<Candidate[]> => {
  if (!Array.isArray(list) || list.length === 0) return [];
  const next: Candidate[] = [];
  for (const cand of list) {
    const photo = cand.savedRirekisho?.draft?.photoDataUrl;
    if (photo && photo.startsWith('data:image/') && photo.length > 90_000) {
      const compressedPhoto = await compressBase64ImageStringIfHeavy(photo, 90_000);
      next.push({
        ...cand,
        savedRirekisho: {
          ...cand.savedRirekisho!,
          draft: {
            ...cand.savedRirekisho!.draft,
            photoDataUrl: compressedPhoto,
          },
        },
      });
    } else {
      next.push(cand);
    }
  }
  return next;
};

const stripRecordPhotoOnly = (rec: SavedRirekishoRecord): SavedRirekishoRecord => {
  if (!rec?.draft?.photoDataUrl) return rec;
  return {
    ...rec,
    draft: {
      ...rec.draft,
      photoDataUrl: '',
    },
  };
};

export const stripSavedRirekishoFromList = (list: Candidate[]): Candidate[] =>
  list.map((c) => {
    if (!c.savedRirekisho) return c;
    const rest = { ...c };
    delete rest.savedRirekisho;
    return rest;
  });

function parseTimestampMs(iso?: string): number {
  if (!iso) return 0;
  const ms = Date.parse(iso);
  return Number.isFinite(ms) ? ms : 0;
}

export const readRirekishoStoreFromLocalStorage = (): Record<string, SavedRirekishoRecord> => {
  if (typeof localStorage === 'undefined') return {};
  try {
    const raw = localStorage.getItem(RIREKISHO_STORE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, SavedRirekishoRecord>;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return {};
    return parsed;
  } catch {
    return {};
  }
};

export const writeRirekishoStoreToLocalStorage = (
  map: Record<string, SavedRirekishoRecord>
): { ok: boolean; strippedPhotos: boolean; errorMessage?: string } => {
  if (typeof localStorage === 'undefined') {
    return { ok: true, strippedPhotos: false };
  }
  const cleanMap: Record<string, SavedRirekishoRecord> = {};
  for (const [id, rec] of Object.entries(map)) {
    if (id && rec && typeof rec === 'object' && rec.draft) {
      cleanMap[id] = rec;
    }
  }
  const fullStr = JSON.stringify(cleanMap);
  if (fullStr.length <= RIREKISHO_STORE_SAFE_BYTES) {
    try {
      localStorage.setItem(RIREKISHO_STORE_KEY, fullStr);
      return { ok: true, strippedPhotos: false };
    } catch {
      // Fall through to photo-stripped write
    }
  }

  const lightMap: Record<string, SavedRirekishoRecord> = {};
  for (const [id, rec] of Object.entries(cleanMap)) {
    lightMap[id] = stripRecordPhotoOnly(rec);
  }
  try {
    localStorage.setItem(RIREKISHO_STORE_KEY, JSON.stringify(lightMap));
    return { ok: true, strippedPhotos: true };
  } catch (err) {
    return {
      ok: false,
      strippedPhotos: true,
      errorMessage:
        err instanceof Error
          ? err.message
          : 'Không đủ dung lượng localStorage cho tokutei_crm_rirekisho_store.',
    };
  }
};

export const upsertRirekishoEntriesToLocalStore = (
  list: Candidate[]
): {
  cvRecords: Array<{ id: string; savedRirekisho: SavedRirekishoRecord }>;
  strippedPhotos: boolean;
} => {
  const cvRecords = list
    .filter((c) => Boolean(c?.id && c.savedRirekisho?.draft))
    .map((c) => ({ id: c.id, savedRirekisho: c.savedRirekisho! }));

  if (cvRecords.length === 0) {
    return { cvRecords: [], strippedPhotos: false };
  }

  const existingMap = readRirekishoStoreFromLocalStorage();
  const nextMap: Record<string, SavedRirekishoRecord> = { ...existingMap };
  for (const { id, savedRirekisho } of cvRecords) {
    const prev = nextMap[id];
    const nextPhoto = savedRirekisho.draft?.photoDataUrl;
    const prevPhoto = prev?.draft?.photoDataUrl;
    nextMap[id] =
      !nextPhoto && prevPhoto
        ? {
            ...savedRirekisho,
            draft: {
              ...savedRirekisho.draft,
              photoDataUrl: prevPhoto,
            },
          }
        : savedRirekisho;
  }

  const writeRes = writeRirekishoStoreToLocalStorage(nextMap);
  return { cvRecords, strippedPhotos: writeRes.strippedPhotos };
};

export const replaceRirekishoLocalStore = (allPeople: Candidate[]): void => {
  const nextMap: Record<string, SavedRirekishoRecord> = {};
  for (const person of allPeople) {
    if (person?.id && person.savedRirekisho?.draft) {
      nextMap[person.id] = person.savedRirekisho;
    }
  }
  writeRirekishoStoreToLocalStorage(nextMap);
};

export const removeRirekishoFromLocalStore = (personId: string): void => {
  if (!personId || typeof localStorage === 'undefined') return;
  const existingMap = readRirekishoStoreFromLocalStorage();
  if (!(personId in existingMap)) return;
  delete existingMap[personId];
  writeRirekishoStoreToLocalStorage(existingMap);
};

export const attachRirekishoFromLocalStore = (list: Candidate[]): Candidate[] => {
  if (!Array.isArray(list) || list.length === 0) return [];
  const storeMap = readRirekishoStoreFromLocalStorage();
  let migratedFromInline = false;
  const nextStoreMap: Record<string, SavedRirekishoRecord> = { ...storeMap };

  const hydrated = list.map((cand) => {
    if (!cand?.id) return cand;
    const stored = storeMap[cand.id];
    const inline = cand.savedRirekisho;

    if (inline?.draft && !stored) {
      nextStoreMap[cand.id] = inline;
      migratedFromInline = true;
      return cand;
    }
    if (stored?.draft && !inline?.draft) {
      return { ...cand, savedRirekisho: stored };
    }
    if (stored?.draft && inline?.draft) {
      const storedTs = parseTimestampMs(stored.updatedAt);
      const inlineTs = parseTimestampMs(inline.updatedAt);
      if (storedTs > inlineTs) {
        return { ...cand, savedRirekisho: stored };
      }
      if (inlineTs > storedTs) {
        nextStoreMap[cand.id] = inline;
        migratedFromInline = true;
      }
    }
    return cand;
  });

  if (migratedFromInline) {
    writeRirekishoStoreToLocalStorage(nextStoreMap);
  }
  return hydrated;
};

export const persistCandidatesWithIdbFallback = async (
  storageKey: string,
  list: Candidate[]
): Promise<PersistCandidatesResult> => {
  if (typeof localStorage === 'undefined') {
    return { mode: 'localStorage', byteSize: 0, offloadedCount: 0 };
  }

  // Always separate savedRirekisho into dedicated tokutei_crm_rirekisho_store
  // so main candidate/student localStorage keys stay ultra-lightweight.
  const { cvRecords, strippedPhotos } = upsertRirekishoEntriesToLocalStore(list);
  const lightweightList = stripSavedRirekishoFromList(list);
  const lightSerialized = JSON.stringify(lightweightList);
  const byteSize = lightSerialized.length;

  const tryWriteLocal = (payloadStr: string): { ok: boolean; err?: string } => {
    try {
      localStorage.setItem(storageKey, payloadStr);
      return { ok: true };
    } catch (e) {
      // Free space from redundant auto-backup snapshot and retry once
      try {
        localStorage.removeItem('tokutei_crm_auto_backup_v1');
        localStorage.setItem(storageKey, payloadStr);
        return { ok: true };
      } catch (retryErr) {
        const msg =
          retryErr instanceof Error
            ? retryErr.message
            : e instanceof Error
            ? e.message
            : String(e);
        return { ok: false, err: msg };
      }
    }
  };

  let wroteLightSync = false;
  let writeErr: string | undefined;

  const res = tryWriteLocal(lightSerialized);
  if (res.ok) {
    wroteLightSync = true;
  } else {
    writeErr = res.err;
  }

  // Also persist full CV records (including portrait photoDataUrl) to IndexedDB as backup
  if (cvRecords.length > 0 && (strippedPhotos || cvRecords.some((r) => Boolean(r.savedRirekisho?.draft?.photoDataUrl)))) {
    try {
      await saveCandidateCvsToIdb(cvRecords);
    } catch {
      // tokutei_crm_rirekisho_store already persisted synchronously
    }
  }

  if (wroteLightSync) {
    return {
      mode: strippedPhotos ? 'indexeddb_offload' : 'localStorage',
      byteSize,
      offloadedCount: cvRecords.length,
    };
  }

  return {
    mode: 'error',
    byteSize,
    offloadedCount: cvRecords.length,
    errorMessage:
      writeErr ||
      'Dung lượng dữ liệu vượt quá giới hạn lưu trữ trình duyệt (localStorage QuotaExceededError).',
  };
};

export const persistJsonWithQuotaCheck = (
  storageKey: string,
  value: unknown
): { ok: boolean; errorMessage?: string } => {
  if (typeof localStorage === 'undefined') return { ok: true };
  try {
    localStorage.setItem(storageKey, JSON.stringify(value));
    return { ok: true };
  } catch (e) {
    return {
      ok: false,
      errorMessage:
        e instanceof Error
          ? e.message
          : 'Không đủ dung lượng localStorage để lưu dữ liệu.',
    };
  }
};
