/**
 * Click-to-copy math formulas on Gemini pages.
 * Supports copying as MathML (for Word), raw LaTeX, or Markdown $$...$$.
 */

import { latexToMathML } from '../shared/math.js';
import { getSettings } from '../shared/settings.js';
import { t } from '../shared/utils.js';
import { showToast } from './notifications.js';

let formulaSettings = {
  mathClickToCopy: true,
  mathCopyMode: 'mathml',
};

function applyMathHoverStyle(element) {
  if (formulaSettings.mathClickToCopy) {
    element.style.cursor = 'pointer';
    element.title = t('mathHoverHint', undefined, '点击复制公式');
  } else {
    element.style.cursor = '';
    element.title = '';
  }
}

export function scanGeminiMathElements() {
  const mathElements = document.querySelectorAll('.math-inline, .math-block');
  mathElements.forEach((el) => {
    if (el.dataset.drwMathBound) return;
    el.dataset.drwMathBound = 'true';
    applyMathHoverStyle(el);
  });
}

function refreshAllMathElements() {
  document.querySelectorAll('[data-drw-math-bound="true"]').forEach(applyMathHoverStyle);
}

async function handleMathClick(e) {
  if (!formulaSettings.mathClickToCopy) return;
  const mathEl = e.target?.closest?.('.math-inline, .math-block');
  if (!mathEl) return;

  const latexCode =
    mathEl.dataset.math ||
    mathEl.querySelector('.math-src')?.textContent?.trim() ||
    mathEl.querySelector('annotation[encoding="application/x-tex"]')?.textContent?.trim();

  if (!latexCode) return;

  e.preventDefault();
  e.stopPropagation();
  e.stopImmediatePropagation();

  try {
    let textToCopy;
    if (formulaSettings.mathCopyMode === 'latex') {
      textToCopy = latexCode;
    } else if (formulaSettings.mathCopyMode === 'dollarLatex') {
      textToCopy = `$$${latexCode}$$`;
    } else {
      const isBlock = mathEl.classList.contains('math-block');
      textToCopy = latexToMathML(latexCode, isBlock) || latexCode;
    }

    await navigator.clipboard.writeText(textToCopy);
    showToast(t('toastMathCopied', undefined, '公式已复制到剪贴板！'), 'success', 2000);
  } catch (err) {
    console.error('[DeepResearchtoWord] Failed to copy formula:', err);
    showToast(t('toastMathCopyFailed', undefined, '复制失败'), 'error', 2500);
  }
}

export async function initFormulaCopy() {
  const settings = await getSettings();
  formulaSettings = {
    mathClickToCopy: settings.mathClickToCopy !== false,
    mathCopyMode: settings.mathCopyMode || 'mathml',
  };

  window.addEventListener('click', handleMathClick, true);
  scanGeminiMathElements();

  if (typeof chrome !== 'undefined' && chrome.storage?.onChanged) {
    chrome.storage.onChanged.addListener((changes) => {
      let changed = false;
      if (changes.mathClickToCopy) {
        formulaSettings.mathClickToCopy = changes.mathClickToCopy.newValue;
        changed = true;
      }
      if (changes.mathCopyMode) {
        formulaSettings.mathCopyMode = changes.mathCopyMode.newValue;
        changed = true;
      }
      if (changed) refreshAllMathElements();
    });
  }
}
