/**
 * CSP-Proof Image Fetcher & Normalizer for Native Word (.docx) Embedding
 * - Uses background service worker proxy FIRST for http(s) images (full host_permissions + OffscreenCanvas PNG conversion,
 *   completely bypassing Gemini page CORS and CSP restrictions!)
 * - Uses pure-JS PNG & JPEG binary header parsers to read exact pixel dimensions without needing DOM <img>!
 * - Rasterizes captured SVG chart data URLs to crisp 2x PNG via OffscreenCanvas/Canvas.
 */

function dataUrlToBytes(dataUrl) {
  const match = String(dataUrl || '').match(/^data:([^;]+);base64,([\s\S]+)$/);
  if (!match) return null;
  const mime = match[1].toLowerCase().trim();
  const binary = atob(match[2].replace(/\s+/g, ''));
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return { mime, bytes };
}

/**
 * Detect PNG/JPEG magic bytes and parse exact width/height in pure JS (zero DOM/CSP needed).
 */
export function parseImageBinaryInfo(bytes) {
  if (!bytes || bytes.length < 24) return null;

  // PNG signature: 89 50 4E 47 0D 0A 1A 0A
  if (
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47 &&
    bytes[4] === 0x0d &&
    bytes[5] === 0x0a &&
    bytes[6] === 0x1a &&
    bytes[7] === 0x0a
  ) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const widthPx = view.getUint32(16, false);
    const heightPx = view.getUint32(20, false);
    return { ext: 'png', widthPx, heightPx };
  }

  // JPEG signature: FF D8
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    let offset = 2;
    while (offset + 9 < bytes.length) {
      if (bytes[offset] !== 0xff) {
        offset++;
        continue;
      }
      const marker = bytes[offset + 1];
      // SOF0..SOF3, SOF5..SOF7, SOF9..SOF11, SOF13..SOF15
      if (
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf)
      ) {
        const heightPx = (bytes[offset + 5] << 8) | bytes[offset + 6];
        const widthPx = (bytes[offset + 7] << 8) | bytes[offset + 8];
        return { ext: 'jpeg', widthPx, heightPx };
      }
      if (marker === 0xd8 || marker === 0xd9 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        offset += 2;
      } else {
        const segLen = (bytes[offset + 2] << 8) | bytes[offset + 3];
        if (segLen < 2) break;
        offset += 2 + segLen;
      }
    }
    return { ext: 'jpeg', widthPx: 0, heightPx: 0 };
  }

  return null;
}

async function blobToPngViaBitmap(blob) {
  if (typeof createImageBitmap !== 'function') return null;
  try {
    const bitmap = await createImageBitmap(blob);
    const widthPx = bitmap.width || 480;
    const heightPx = bitmap.height || 320;
    let pngBlob = null;

    if (typeof OffscreenCanvas !== 'undefined') {
      const oc = new OffscreenCanvas(widthPx, heightPx);
      const ctx = oc.getContext('2d');
      ctx.drawImage(bitmap, 0, 0, widthPx, heightPx);
      pngBlob = await oc.convertToBlob({ type: 'image/png' });
    } else if (typeof document !== 'undefined') {
      const c = document.createElement('canvas');
      c.width = widthPx;
      c.height = heightPx;
      c.getContext('2d').drawImage(bitmap, 0, 0, widthPx, heightPx);
      const decoded = dataUrlToBytes(c.toDataURL('image/png'));
      bitmap.close();
      return decoded ? { bytes: decoded.bytes, ext: 'png', widthPx, heightPx } : null;
    }

    bitmap.close();
    if (pngBlob) {
      const bytes = new Uint8Array(await pngBlob.arrayBuffer());
      return { bytes, ext: 'png', widthPx, heightPx };
    }
  } catch {
    // fall through
  }
  return null;
}

async function rasterizeSvgDataUrl(svgDataUrl, hintWidth = 640, hintHeight = 400) {
  if (typeof Image === 'undefined' || typeof document === 'undefined') return null;

  const tryLoad = (url) =>
    new Promise((resolve) => {
      const img = new Image();
      img.onload = () => {
        try {
          const w = Math.max(120, Math.round(img.naturalWidth || hintWidth || 640));
          const h = Math.max(80, Math.round(img.naturalHeight || hintHeight || 400));
          const scale = 2;
          const canvas = document.createElement('canvas');
          canvas.width = w * scale;
          canvas.height = h * scale;
          const ctx = canvas.getContext('2d');
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          ctx.scale(scale, scale);
          ctx.drawImage(img, 0, 0, w, h);
          const decoded = dataUrlToBytes(canvas.toDataURL('image/png'));
          resolve(decoded ? { bytes: decoded.bytes, ext: 'png', widthPx: w, heightPx: h } : null);
        } catch {
          resolve(null);
        }
      };
      img.onerror = () => resolve(null);
      img.src = url;
    });

  // Try Blob URL first (works better under strict data: CSP), then raw data URL
  try {
    const svgText = decodeURIComponent(svgDataUrl.replace(/^data:image\/svg\+xml;charset=utf-8,/i, ''));
    const blobUrl = URL.createObjectURL(new Blob([svgText], { type: 'image/svg+xml;charset=utf-8' }));
    const res = await tryLoad(blobUrl);
    URL.revokeObjectURL(blobUrl);
    if (res) return res;
  } catch {
    // fall through
  }

  return await tryLoad(svgDataUrl);
}

async function fetchViaBackground(url) {
  if (typeof chrome === 'undefined' || !chrome.runtime?.sendMessage) {
    return null;
  }
  try {
    const resp = await chrome.runtime.sendMessage({
      action: 'fetchImageAsDataUrl',
      url,
    });
    if (resp?.success && resp.dataUrl) {
      return resp;
    }
  } catch {
    // ignore
  }
  return null;
}

export async function fetchImageForDocx(src, hintWidth = 0, hintHeight = 0) {
  if (!src || typeof src !== 'string') return null;

  try {
    // 1. SVG data URL (captured inline <svg> chart/diagram)
    if (src.startsWith('data:image/svg+xml')) {
      return await rasterizeSvgDataUrl(src, hintWidth, hintHeight);
    }

    // 2. Raster data URL (PNG/JPEG/WebP — e.g. captured <canvas> or inline data URI)
    if (src.startsWith('data:image/')) {
      const decoded = dataUrlToBytes(src);
      if (!decoded) return null;
      const bin = parseImageBinaryInfo(decoded.bytes);
      if (bin) {
        return {
          bytes: decoded.bytes,
          ext: bin.ext,
          widthPx: bin.widthPx || hintWidth || 480,
          heightPx: bin.heightPx || hintHeight || 320,
        };
      }
      // WebP/GIF data URL -> convert via createImageBitmap
      const blob = new Blob([decoded.bytes], { type: decoded.mime });
      return await blobToPngViaBitmap(blob);
    }

    // 3. Blob URL (same-origin page blob)
    if (src.startsWith('blob:')) {
      const res = await fetch(src);
      if (!res.ok) return null;
      const blob = await res.blob();
      const bytes = new Uint8Array(await blob.arrayBuffer());
      const bin = parseImageBinaryInfo(bytes);
      if (bin) {
        return {
          bytes,
          ext: bin.ext,
          widthPx: bin.widthPx || hintWidth || 480,
          heightPx: bin.heightPx || hintHeight || 320,
        };
      }
      return await blobToPngViaBitmap(blob);
    }

    // 4. HTTP / HTTPS URL -> ALWAYS try background service worker FIRST (bypasses CORS + Gemini CSP!)
    if (src.startsWith('http://') || src.startsWith('https://')) {
      const bg = await fetchViaBackground(src);
      if (bg?.dataUrl) {
        const decoded = dataUrlToBytes(bg.dataUrl);
        if (decoded) {
          const bin = parseImageBinaryInfo(decoded.bytes);
          if (bin) {
            return {
              bytes: decoded.bytes,
              ext: bin.ext,
              widthPx: bg.widthPx || bin.widthPx || hintWidth || 480,
              heightPx: bg.heightPx || bin.heightPx || hintHeight || 320,
            };
          }
          const blob = new Blob([decoded.bytes], { type: decoded.mime });
          const converted = await blobToPngViaBitmap(blob);
          if (converted) return converted;
        }
      }

      // Direct fetch fallback (for Node tests or non-extension environments)
      try {
        const res = await fetch(src, { credentials: 'include' });
        if (res.ok) {
          const blob = await res.blob();
          const bytes = new Uint8Array(await blob.arrayBuffer());
          const bin = parseImageBinaryInfo(bytes);
          if (bin) {
            return {
              bytes,
              ext: bin.ext,
              widthPx: bin.widthPx || hintWidth || 480,
              heightPx: bin.heightPx || hintHeight || 320,
            };
          }
          const converted = await blobToPngViaBitmap(blob);
          if (converted) return converted;
        }
      } catch {
        // ignore
      }
    }
  } catch (err) {
    console.warn('[DeepResearchtoWord] Failed to embed image:', src, err);
  }

  return null;
}
