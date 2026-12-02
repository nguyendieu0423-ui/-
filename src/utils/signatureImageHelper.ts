import {
  deleteGenericMediaDataUrl,
  loadGenericMediaDataUrl,
  MAX_IMAGE_TARGET_BYTES,
  saveGenericMediaDataUrl,
} from './idbMediaStorage';

export const NYUKAN_SIGNATURE_IDB_KEY = '__nyukan_signature_png__';

function readBlobAsDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(reader.error || new Error('File read error'));
    reader.readAsDataURL(blob);
  });
}

function loadImageElement(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Failed to decode signature image'));
    img.src = src;
  });
}

function approxDataUrlBytes(dataUrl: string): number {
  const idx = dataUrl.indexOf(',');
  const b64 = idx >= 0 ? dataUrl.slice(idx + 1) : dataUrl;
  return Math.floor((b64.length * 3) / 4);
}

/**
 * Strips light/white paper background from an uploaded handwritten signature image,
 * auto-crops transparent margins, scales cleanly within <= 150KB, and returns a transparent PNG DataURL.
 */
export async function processSignatureImageToTransparentPng(
  file: File,
  maxBytes = MAX_IMAGE_TARGET_BYTES
): Promise<string> {
  if (typeof document === 'undefined') {
    throw new Error('Canvas is unavailable in non-browser environment.');
  }
  const rawDataUrl = await readBlobAsDataUrl(file);
  const img = await loadImageElement(rawDataUrl);

  const srcMaxSide = 900;
  const scale = Math.min(1, srcMaxSide / Math.max(img.width || 1, img.height || 1));
  const w = Math.max(40, Math.round((img.width || 400) * scale));
  const h = Math.max(24, Math.round((img.height || 180) * scale));

  const workCanvas = document.createElement('canvas');
  workCanvas.width = w;
  workCanvas.height = h;
  const ctx = workCanvas.getContext('2d');
  if (!ctx) throw new Error('Canvas 2D context unavailable.');
  ctx.drawImage(img, 0, 0, w, h);

  const imgData = ctx.getImageData(0, 0, w, h);
  const data = imgData.data;

  let minX = w;
  let minY = h;
  let maxX = -1;
  let maxY = -1;

  for (let y = 0; y < h; y += 1) {
    for (let x = 0; x < w; x += 1) {
      const i = (y * w + x) * 4;
      const r = data[i];
      const g = data[i + 1];
      const b = data[i + 2];
      const a = data[i + 3];

      if (a < 20) {
        data[i + 3] = 0;
        continue;
      }

      const maxCh = Math.max(r, g, b);
      const minCh = Math.min(r, g, b);
      const lum = (r * 299 + g * 587 + b * 114) / 1000;
      const chroma = maxCh - minCh;

      // Remove white/light-gray paper background while keeping ink crisp
      if (lum > 218 && chroma < 32) {
        data[i + 3] = 0;
      } else if (lum > 185 && chroma < 28) {
        const edgeAlpha = Math.max(0, Math.min(255, Math.round(((218 - lum) / 33) * a)));
        data[i + 3] = edgeAlpha;
      }

      if (data[i + 3] > 24) {
        if (x < minX) minX = x;
        if (y < minY) minY = y;
        if (x > maxX) maxX = x;
        if (y > maxY) maxY = y;
      }
    }
  }

  ctx.putImageData(imgData, 0, 0);

  // If image had ink pixels, crop tightly with small padding
  const pad = 6;
  const cropX = maxX >= minX ? Math.max(0, minX - pad) : 0;
  const cropY = maxY >= minY ? Math.max(0, minY - pad) : 0;
  const cropW = maxX >= minX ? Math.min(w - cropX, maxX - minX + 1 + pad * 2) : w;
  const cropH = maxY >= minY ? Math.min(h - cropY, maxY - minY + 1 + pad * 2) : h;

  let targetWidth = Math.min(420, cropW);
  for (let attempt = 0; attempt < 5; attempt += 1) {
    const outScale = Math.min(1, targetWidth / Math.max(1, cropW));
    const outW = Math.max(36, Math.round(cropW * outScale));
    const outH = Math.max(20, Math.round(cropH * outScale));

    const outCanvas = document.createElement('canvas');
    outCanvas.width = outW;
    outCanvas.height = outH;
    const outCtx = outCanvas.getContext('2d');
    if (!outCtx) break;
    outCtx.clearRect(0, 0, outW, outH);
    outCtx.drawImage(workCanvas, cropX, cropY, cropW, cropH, 0, 0, outW, outH);

    const pngUrl = outCanvas.toDataURL('image/png');
    if (approxDataUrlBytes(pngUrl) <= maxBytes || attempt === 4) {
      return pngUrl;
    }
    targetWidth = Math.round(targetWidth * 0.72);
  }

  return workCanvas.toDataURL('image/png');
}

export async function saveNyukanSignatureDataUrl(dataUrl: string): Promise<void> {
  await saveGenericMediaDataUrl(NYUKAN_SIGNATURE_IDB_KEY, dataUrl);
}

export async function loadNyukanSignatureDataUrl(): Promise<string | null> {
  return loadGenericMediaDataUrl(NYUKAN_SIGNATURE_IDB_KEY);
}

export async function deleteNyukanSignatureDataUrl(): Promise<void> {
  await deleteGenericMediaDataUrl(NYUKAN_SIGNATURE_IDB_KEY);
}

export function extractBase64FromDataUrl(dataUrl?: string | null): string | null {
  if (!dataUrl || typeof dataUrl !== 'string') return null;
  const commaIdx = dataUrl.indexOf(',');
  return commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : dataUrl;
}

export function decodeDataUrlToUint8Array(dataUrl?: string | null): Uint8Array | null {
  const b64 = extractBase64FromDataUrl(dataUrl);
  if (!b64) return null;
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(b64, 'base64'));
  }
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

/** Reads pixel dimensions from a PNG DataURL header (IHDR chunk). */
export function getPngDimensionsFromDataUrl(dataUrl?: string | null): { width: number; height: number } {
  const bytes = decodeDataUrlToUint8Array(dataUrl);
  if (bytes && bytes.length >= 24 && bytes[0] === 0x89 && bytes[1] === 0x50) {
    const w = (bytes[16] << 24) | (bytes[17] << 16) | (bytes[18] << 8) | bytes[19];
    const h = (bytes[20] << 24) | (bytes[21] << 16) | (bytes[22] << 8) | bytes[23];
    if (w > 0 && h > 0) return { width: w >>> 0, height: h >>> 0 };
  }
  return { width: 280, height: 100 };
}
