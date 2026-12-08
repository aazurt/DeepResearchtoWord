/**
 * Shared utility helpers: filename generation, emoji stripping, i18n, downloads.
 */

export function t(key, substitutions, fallback = '') {
  try {
    if (typeof chrome !== 'undefined' && chrome.i18n?.getMessage) {
      const msg = chrome.i18n.getMessage(key, substitutions);
      if (msg) return msg;
    }
  } catch {
    // ignore outside extension context
  }
  return fallback || key;
}

export function formatFileTimestamp() {
  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  return [
    now.getFullYear(),
    pad(now.getMonth() + 1),
    pad(now.getDate()),
    pad(now.getHours()),
    pad(now.getMinutes()),
    pad(now.getSeconds()),
  ].join('-');
}

export function cleanFileStem(name, maxLength = 60) {
  return String(name || '')
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, maxLength)
    .replace(/[. ]+$/, '');
}

export function composeExportFilename(content, options = {}) {
  const timestamp = formatFileTimestamp();
  const fallback = options.fallbackPrefix || 'Gemini_DeepResearch';

  if (options.title && typeof options.title === 'string') {
    const cleanTitle = cleanFileStem(options.title, options.titleMaxLength || 60);
    if (cleanTitle) {
      return `${cleanTitle}_${timestamp}`;
    }
  }

  if (content && typeof content === 'string') {
    const firstLine = content
      .split('\n')
      .map((l) => l.trim())
      .find((l) => l && !l.startsWith('---') && !l.startsWith('```'));
    if (firstLine) {
      const stripped = firstLine
        .replace(/^#+\s*/, '')
        .replace(/[*_`[\]()]/g, '')
        .trim();
      const seed = cleanFileStem(stripped, options.contentMaxLength || 36);
      if (seed) {
        return `${seed}_${timestamp}`;
      }
    }
  }

  return `${fallback}_${timestamp}`;
}

export function stripEmojis(text) {
  if (!text) return '';
  let out = text;
  // Convert keycap digits to numbered labels
  for (let d = 0; d <= 9; d++) {
    out = out.replace(new RegExp(`${d}\\uFE0F?\\u20E3`, 'gu'), `${d}. `);
  }
  out = out.replace(/🔟/gu, '10. ');
  // Strip emoji ranges while preserving CJK, math symbols, arrows, etc.
  out = out.replace(
    /[\u{1F300}-\u{1F9FF}\u{1FA00}-\u{1FAFF}\u{1F000}-\u{1F02F}\u{1F0A0}-\u{1F0FF}\u{1F100}-\u{1F64F}\u{1F680}-\u{1F6FF}\u{2600}-\u{26FF}\u{2700}-\u{27BF}\u{FE0F}]/gu,
    ''
  );
  return out;
}

export function triggerBlobDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  setTimeout(() => {
    link.remove();
    URL.revokeObjectURL(url);
  }, 1500);
}

export function encodeHtmlEntities(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}
