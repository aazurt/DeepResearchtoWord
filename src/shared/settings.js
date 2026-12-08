/**
 * Default settings and storage helpers for DeepResearchtoWord
 */

export const DEFAULT_SETTINGS = {
  // Word styling preset: 'gemini' | 'academic' | 'business'
  stylePreset: 'gemini',
  // Unified document font choice: 'auto' | 'yahei' | 'dengxian' | 'songti' | 'fangsong' | 'kaiti'
  fontFamily: 'yahei',
  // Line spacing choice: 'compact' (1.25x) | 'normal' (1.5x, Gemini default) | 'relaxed' (1.75x)
  lineSpacingMode: 'normal',
  // Page numbers in footer
  showPageNumbers: true,
  // Document formatting options
  stripHorizontalRules: false,
  stripEmoji: false,
  preserveLineBreaks: false,
  plainTextNumbering: false,
  // Gemini Deep Research options
  includeReferences: true,
  includeUnusedReferences: false,
  appendChatUrl: false,
  historyScrollSeconds: 4,
  // Quick-export floating/toolbar button next to native export button
  showQuickExportButton: true,
  // Formula click-to-copy options
  mathClickToCopy: true,
  mathCopyMode: 'mathml', // 'mathml' | 'latex' | 'dollarLatex'
};

export function getSettings() {
  return new Promise((resolve) => {
    try {
      if (typeof chrome !== 'undefined' && chrome.storage?.sync) {
        chrome.storage.sync.get(DEFAULT_SETTINGS, (data) => {
          resolve({ ...DEFAULT_SETTINGS, ...(data || {}) });
        });
      } else {
        resolve({ ...DEFAULT_SETTINGS });
      }
    } catch {
      resolve({ ...DEFAULT_SETTINGS });
    }
  });
}

export function saveSettings(partial) {
  return new Promise((resolve) => {
    try {
      if (typeof chrome !== 'undefined' && chrome.storage?.sync) {
        chrome.storage.sync.set(partial, () => resolve(true));
      } else {
        resolve(false);
      }
    } catch {
      resolve(false);
    }
  });
}
