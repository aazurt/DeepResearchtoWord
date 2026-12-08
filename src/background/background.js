/**
 * DeepResearchtoWord MV3 Background Service Worker
 * - Injects content scripts into already-open Gemini tabs upon install
 * - Fetches any cross-origin image (Google-authenticated or public web) without CORS/CSP blocks,
 *   converts WebP/AVIF/GIF/SVG to PNG via OffscreenCanvas, and returns exact pixel dimensions!
 */

chrome.runtime.onInstalled.addListener(async (details) => {
  if (details.reason === 'install') {
    await injectIntoOpenGeminiTabs();
  }
});

async function injectIntoOpenGeminiTabs() {
  try {
    const tabs = await chrome.tabs.query({ url: ['https://gemini.google.com/*'] });
    for (const tab of tabs) {
      if (!tab.id || tab.discarded || tab.status === 'loading') continue;
      try {
        await chrome.scripting.insertCSS({
          target: { tabId: tab.id },
          files: ['content/gemini.css'],
        });
        await chrome.scripting.executeScript({
          target: { tabId: tab.id },
          files: ['content/content.js'],
        });
      } catch (err) {
        console.debug('[DeepResearchtoWord] Skipped tab injection:', tab.id, err?.message);
      }
    }
  } catch (err) {
    console.debug('[DeepResearchtoWord] Tab query failed:', err?.message);
  }
}

function uint8ToBase64(bytes) {
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

async function fetchImageBlob(url) {
  const isGoogleHost = /(?:^|\.)(?:google\.com|googleusercontent\.com|gstatic\.com|googleapis\.com)$/i.test(
    new URL(url).hostname
  );

  const strategies = isGoogleHost ? ['include', 'omit'] : ['omit', 'include'];
  let lastError = null;

  for (const credentials of strategies) {
    try {
      const res = await fetch(url, { credentials, redirect: 'follow' });
      if (res.ok) {
        const ct = (res.headers.get('content-type') || '').toLowerCase();
        // Reject HTML login/error pages returned with HTTP 200
        if (ct.includes('text/html') || ct.includes('application/json')) {
          lastError = new Error(`Non-image response: ${ct}`);
          continue;
        }
        const blob = await res.blob();
        if (blob && blob.size > 0) return blob;
      } else {
        lastError = new Error(`HTTP ${res.status}`);
      }
    } catch (err) {
      lastError = err;
    }
  }

  throw lastError || new Error('Image fetch failed');
}

async function normalizeBlobInWorker(blob) {
  const mime = (blob.type || '').toLowerCase();

  // Try createImageBitmap + OffscreenCanvas to get exact dimensions and convert WebP/AVIF/GIF -> PNG
  if (typeof createImageBitmap === 'function' && typeof OffscreenCanvas === 'function') {
    try {
      const bitmap = await createImageBitmap(blob);
      const widthPx = bitmap.width || 480;
      const heightPx = bitmap.height || 320;

      // Keep native PNG or JPEG bytes directly (faster & lossless), convert WebP/AVIF/GIF/other to PNG
      if (mime === 'image/png' || mime === 'image/jpeg' || mime === 'image/jpg') {
        bitmap.close();
        const bytes = new Uint8Array(await blob.arrayBuffer());
        const ext = mime === 'image/png' ? 'png' : 'jpeg';
        return {
          dataUrl: `data:image/${ext};base64,${uint8ToBase64(bytes)}`,
          ext,
          widthPx,
          heightPx,
        };
      }

      const canvas = new OffscreenCanvas(widthPx, heightPx);
      const ctx = canvas.getContext('2d');
      ctx.drawImage(bitmap, 0, 0, widthPx, heightPx);
      bitmap.close();
      const pngBlob = await canvas.convertToBlob({ type: 'image/png' });
      const pngBytes = new Uint8Array(await pngBlob.arrayBuffer());
      return {
        dataUrl: `data:image/png;base64,${uint8ToBase64(pngBytes)}`,
        ext: 'png',
        widthPx,
        heightPx,
      };
    } catch {
      // Fallback below if createImageBitmap cannot decode this mime
    }
  }

  const bytes = new Uint8Array(await blob.arrayBuffer());
  const ext = mime.includes('jpeg') || mime.includes('jpg') ? 'jpeg' : 'png';
  return {
    dataUrl: `data:${mime || 'image/png'};base64,${uint8ToBase64(bytes)}`,
    ext,
    widthPx: 0,
    heightPx: 0,
  };
}

// Enforce Chrome's captureVisibleTab quota (max 2 calls/sec)
let lastCaptureAt = 0;
const MIN_CAPTURE_INTERVAL_MS = 580;

function dataUrlToBlob(dataUrl) {
  const commaIdx = String(dataUrl || '').indexOf(',');
  const header = dataUrl.slice(0, commaIdx);
  const b64 = dataUrl.slice(commaIdx + 1);
  const mime = (header.match(/data:([^;]+)/) || [])[1] || 'image/png';
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new Blob([bytes], { type: mime });
}

async function captureAndCropTabRegion(windowId, rect, dpr = 1) {
  const now = Date.now();
  const waitMs = Math.max(0, MIN_CAPTURE_INTERVAL_MS - (now - lastCaptureAt));
  if (waitMs > 0) {
    await new Promise((r) => setTimeout(r, waitMs));
  }
  lastCaptureAt = Date.now();

  const fullDataUrl = await chrome.tabs.captureVisibleTab(windowId, { format: 'png' });
  const fullBlob = dataUrlToBlob(fullDataUrl);
  const bitmap = await createImageBitmap(fullBlob);

  try {
    const scale = Number.isFinite(dpr) && dpr > 0 ? dpr : 1;
    // Compute crop box in physical bitmap pixels, clamped to bitmap bounds
    const sx = Math.max(0, Math.min(bitmap.width - 1, Math.round(rect.left * scale)));
    const sy = Math.max(0, Math.min(bitmap.height - 1, Math.round(rect.top * scale)));
    const sw = Math.max(1, Math.min(bitmap.width - sx, Math.round(rect.width * scale)));
    const sh = Math.max(1, Math.min(bitmap.height - sy, Math.round(rect.height * scale)));

    const canvas = new OffscreenCanvas(sw, sh);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(bitmap, sx, sy, sw, sh, 0, 0, sw, sh);

    const croppedBlob = await canvas.convertToBlob({ type: 'image/png' });
    const bytes = new Uint8Array(await croppedBlob.arrayBuffer());

    return {
      dataUrl: `data:image/png;base64,${uint8ToBase64(bytes)}`,
      widthPx: Math.round(sw / scale),
      heightPx: Math.round(sh / scale),
      pixelWidth: sw,
      pixelHeight: sh,
    };
  } finally {
    bitmap.close();
  }
}

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message?.action === 'fetchImageAsDataUrl' && typeof message.url === 'string') {
    (async () => {
      try {
        const blob = await fetchImageBlob(message.url);
        const result = await normalizeBlobInWorker(blob);
        sendResponse({ success: true, ...result });
      } catch (err) {
        sendResponse({ success: false, error: err?.message || 'Fetch failed' });
      }
    })();
    return true;
  }

  if (message?.action === 'captureTabRegion' && message.rect) {
    (async () => {
      try {
        const windowId = sender?.tab?.windowId ?? chrome.windows.WINDOW_ID_CURRENT;
        const result = await captureAndCropTabRegion(windowId, message.rect, message.dpr || 1);
        sendResponse({ success: true, ...result });
      } catch (err) {
        sendResponse({ success: false, error: err?.message || 'Capture failed' });
      }
    })();
    return true;
  }

  return false;
});
