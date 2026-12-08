/**
 * Gemini Share Page (/share/*) Export Buttons Injector
 * Injects "保存为 Word" and "保存为 Markdown" pill buttons before the native "Try Gemini Canvas" button.
 */

import { t } from '../shared/utils.js';
import { exportCanvasAs } from './injectCanvas.js';

const SHARE_PATH_PATTERN = /^\/share\/[^/]+/;

const WORD_SVG = `<svg viewBox="0 0 24 24" fill="currentColor" width="18" height="18" aria-hidden="true"><path d="M14,2H6A2,2 0 0,0 4,4V20A2,2 0 0,0 6,22H18A2,2 0 0,0 20,20V8L14,2M18,20H6V4H13V9H18V20M7,12H9L10,16.5L11.2,12H12.8L14,16.5L15,12H17L15,19H13.2L12,14.5L10.8,19H9L7,12Z"/></svg>`;
const MD_SVG = `<svg viewBox="0 0 24 24" fill="currentColor" width="18" height="18" aria-hidden="true"><path d="M20.56 18H3.44C2.65 18 2 17.37 2 16.59V7.41C2 6.63 2.65 6 3.44 6H20.56C21.35 6 22 6.63 22 7.41V16.59C22 17.37 21.35 18 20.56 18M6.81 15.19V11.53L8.73 13.88L10.65 11.53V15.19H12.58V8.81H10.65L8.73 11.16L6.81 8.81H4.89V15.19H6.81M19.69 12H17.77V8.81H15.85V12H13.92L16.81 15.28L19.69 12Z"/></svg>`;

export function scanSharePageButtons() {
  if (!SHARE_PATH_PATTERN.test(location.pathname)) return;

  const nativeCanvasButton = document.querySelector('button[data-test-id="copy-canvas-button"]');
  if (!nativeCanvasButton) return;

  const actionButtons = nativeCanvasButton.closest('.action-buttons');
  if (!actionButtons || actionButtons.querySelector('.drw-share-export-buttons')) return;

  const group = document.createElement('div');
  group.className = 'drw-share-export-buttons';

  const makeBtn = (label, svg, format) => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'drw-share-export-button';
    btn.innerHTML = `${svg}<span>${label}</span>`;
    btn.addEventListener('click', async (e) => {
      e.stopPropagation();
      e.preventDefault();
      await exportCanvasAs(format, btn);
    });
    return btn;
  };

  group.append(
    makeBtn(t('btnExportWord', undefined, '保存为 Word'), WORD_SVG, 'docx'),
    makeBtn(t('btnExportMd', undefined, '保存为 Markdown'), MD_SVG, 'md')
  );

  nativeCanvasButton.insertAdjacentElement('beforebegin', group);
}
