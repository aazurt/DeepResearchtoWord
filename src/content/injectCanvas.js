/**
 * Gemini Deep Research / Canvas Exporter UI Injector
 * 1. Injects "导出 Word" AND "导出 MD" one-click pill buttons directly next to the native Export/Share button
 * 2. Injects "保存为 Word" & "保存为 Markdown" into legacy & Luminous Canvas/Deep Research export menus
 * 3. Tracks exact panel context so exporting ALWAYS exports the report you clicked!
 */

import { getSettings } from '../shared/settings.js';
import { t } from '../shared/utils.js';
import { extractCanvasReport, findCanvasEditorElement, findPanelRoot, isElementVisible } from './extractGemini.js';
import { showToast } from './notifications.js';

const WORD_SVG = `<svg viewBox="0 0 24 24" fill="currentColor" width="17" height="17" aria-hidden="true"><path d="M14,2H6A2,2 0 0,0 4,4V20A2,2 0 0,0 6,22H18A2,2 0 0,0 20,20V8L14,2M18,20H6V4H13V9H18V20M7,12H9L10,16.5L11.2,12H12.8L14,16.5L15,12H17L15,19H13.2L12,14.5L10.8,19H9L7,12Z"/></svg>`;
const MD_SVG = `<svg viewBox="0 0 24 24" fill="currentColor" width="17" height="17" aria-hidden="true"><path d="M20.56 18H3.44C2.65 18 2 17.37 2 16.59V7.41C2 6.63 2.65 6 3.44 6H20.56C21.35 6 22 6.63 22 7.41V16.59C22 17.37 21.35 18 20.56 18M6.81 15.19V11.53L8.73 13.88L10.65 11.53V15.19H12.58V8.81H10.65L8.73 11.16L6.81 8.81H4.89V15.19H6.81M19.69 12H17.77V8.81H15.85V12H13.92L16.81 15.28L19.69 12Z"/></svg>`;

let lastDeepResearchExportClickAt = 0;
let lastClickedPanelRoot = null;
let quickButtonEnabled = true;

function dismissActiveMenu() {
  const backdrop = document.querySelector('.cdk-overlay-backdrop');
  if (backdrop) backdrop.click();
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true }));
}

export async function exportCanvasAs(format, sourceButton = null) {
  const settings = await getSettings();

  // Resolve exact panel context: prefer sourceButton's panel, then lastClickedPanelRoot if still visible
  let contextNode = sourceButton && findPanelRoot(sourceButton) ? sourceButton : null;
  if (!contextNode && lastClickedPanelRoot && isElementVisible(lastClickedPanelRoot)) {
    contextNode = lastClickedPanelRoot;
  }

  const report = extractCanvasReport(settings, contextNode);

  if (!report || !report.markdown) {
    showToast(t('toastNoReport', undefined, '未检测到已打开的 Deep Research / Canvas 报告'), 'error');
    return false;
  }

  document.dispatchEvent(
    new CustomEvent(format === 'md' ? 'drw:export-md' : 'drw:export-word', {
      detail: {
        blocks: report.blocks,
        content: report.markdown,
        documentTitle: report.title,
        sourceButton,
      },
    })
  );
  return true;
}

function isLuminousShareTrigger(element) {
  const trigger = element.closest('[data-test-id="consolidated-share-button"]');
  if (!trigger) return false;
  return (
    !!trigger.querySelector('.lm-enabled, .lumi-symbols') ||
    !!trigger.closest('gem-popover, [class*="luminous"], [class*="lm-"]')
  );
}

function hasRecentDeepResearchExportClick() {
  return Date.now() - lastDeepResearchExportClickAt < 1800;
}

function locateLuminousMenuItem(menu) {
  return (
    menu.querySelector('export-to-docs-button gem-menu-item[data-test-id="export-to-docs-button"]') ||
    menu.querySelector('gem-menu-item')
  );
}

function isLuminousExportMenu(menu) {
  if (!menu) return false;
  if (menu.matches?.('gem-menu[panelclass="share-dropdown-menu"]')) return true;
  return (
    hasRecentDeepResearchExportClick() &&
    !!menu.closest('.mat-mdc-menu-panel') &&
    !!locateLuminousMenuItem(menu)
  );
}

function queryLuminousExportMenus() {
  return Array.from(
    document.querySelectorAll('gem-menu[panelclass="share-dropdown-menu"], .mat-mdc-menu-panel .mat-mdc-menu-content')
  ).filter(isLuminousExportMenu);
}

function buildLuminousMenuOption(sourceItem, fontIcon, label, value, testId) {
  const item = sourceItem.cloneNode(true);
  item.classList.add('drw-gemini-menu-item');
  item.setAttribute('role', 'menuitem');
  item.setAttribute('value', value);
  item.setAttribute('leadingicon', fontIcon);
  item.setAttribute('data-test-id', testId);
  item.setAttribute('tabindex', '-1');
  item.setAttribute('aria-disabled', 'false');
  item.removeAttribute('jslog');
  item.removeAttribute('data-active');

  item.querySelector('gem-menu-item-content')?.classList.remove('active');

  const icon = item.querySelector('mat-icon');
  if (icon) {
    icon.setAttribute('fonticon', fontIcon);
    icon.setAttribute('data-mat-icon-name', fontIcon);
    icon.setAttribute('data-mat-icon-namespace', 'lumi-symbols');
    icon.textContent = '';
  }

  const labelNode =
    item.querySelector('.label span') ||
    item.querySelector('.label-container span span') ||
    item.querySelector('.label') ||
    item.querySelector('span');
  if (labelNode) labelNode.textContent = label;

  return item;
}

function populateLuminousExportMenu() {
  const menus = queryLuminousExportMenus();
  menus.forEach((menu) => {
    if (menu.querySelector('.drw-canvas-docx-button') || menu.querySelector('.drw-canvas-md-button')) {
      return;
    }

    const templateItem = locateLuminousMenuItem(menu);
    if (!templateItem) return;

    const wordWrapper = document.createElement('div');
    wordWrapper.className = 'drw-canvas-docx-button ng-star-inserted';
    const wordItem = buildLuminousMenuOption(
      templateItem,
      'docs',
      t('btnExportWord', undefined, '保存为 Word'),
      'word',
      'drw-word-export-button'
    );
    wordWrapper.appendChild(wordItem);

    const mdWrapper = document.createElement('div');
    mdWrapper.className = 'drw-canvas-md-button ng-star-inserted';
    const mdItem = buildLuminousMenuOption(
      templateItem,
      'article',
      t('btnExportMd', undefined, '保存为 Markdown'),
      'markdown',
      'drw-markdown-export-button'
    );
    mdWrapper.appendChild(mdItem);

    const anchor =
      menu.querySelector('copy-button[data-test-id="copy-button"]') ||
      menu.querySelector('copy-button') ||
      menu.querySelector('export-to-docs-button');
    if (anchor) {
      anchor.insertAdjacentElement('afterend', wordWrapper);
    } else {
      menu.appendChild(wordWrapper);
    }
    wordWrapper.insertAdjacentElement('afterend', mdWrapper);

    wordItem.addEventListener('click', async (e) => {
      e.stopPropagation();
      e.preventDefault();
      await exportCanvasAs('docx', wordItem);
      dismissActiveMenu();
    });

    mdItem.addEventListener('click', async (e) => {
      e.stopPropagation();
      e.preventDefault();
      await exportCanvasAs('md', mdItem);
      dismissActiveMenu();
    });
  });
}

function locateLegacyCopyRow(menuContent, copyButton) {
  let node = copyButton;
  while (node && node !== menuContent) {
    if (node.parentNode === menuContent && node.matches?.('[mat-menu-item], .mat-focus-indicator')) {
      return node;
    }
    node = node.parentElement;
  }
  return null;
}

function populateLegacyExportMenu() {
  const menuContents = document.querySelectorAll('.mat-mdc-menu-panel .mat-mdc-menu-content');
  menuContents.forEach((menuContent) => {
    if (menuContent.querySelector('.drw-canvas-docx-button') || menuContent.querySelector('.drw-canvas-md-button')) {
      return;
    }

    const exportToDocsButton = menuContent.querySelector('button[data-test-id="export-to-docs-button"]');
    if (!exportToDocsButton) return;

    const copyButton = menuContent.querySelector('copy-button');

    const createLegacyItem = (cls, label, svgHtml) => {
      const wrapper = document.createElement('div');
      wrapper.className = `${cls} ng-star-inserted`;

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'mat-mdc-menu-item mat-focus-indicator menu-item-button';
      btn.setAttribute('mat-menu-item', '');
      btn.setAttribute('role', 'menuitem');
      btn.setAttribute('tabindex', '0');
      btn.innerHTML = `
        <mat-icon role="img" class="mat-icon notranslate mat-icon-no-color" aria-hidden="true">${svgHtml}</mat-icon>
        <span class="mat-mdc-menu-item-text"> ${label}</span>
      `;
      wrapper.appendChild(btn);
      return { wrapper, btn };
    };

    const word = createLegacyItem('drw-canvas-docx-button', t('btnExportWord', undefined, '保存为 Word'), WORD_SVG);
    const md = createLegacyItem('drw-canvas-md-button', t('btnExportMd', undefined, '保存为 Markdown'), MD_SVG);

    const anchor = copyButton ? locateLegacyCopyRow(menuContent, copyButton) || copyButton : exportToDocsButton;
    anchor.insertAdjacentElement('afterend', word.wrapper);
    word.wrapper.insertAdjacentElement('afterend', md.wrapper);

    word.btn.addEventListener('click', async (e) => {
      e.stopPropagation();
      e.preventDefault();
      await exportCanvasAs('docx', word.btn);
      dismissActiveMenu();
    });

    md.btn.addEventListener('click', async (e) => {
      e.stopPropagation();
      e.preventDefault();
      await exportCanvasAs('md', md.btn);
      dismissActiveMenu();
    });
  });
}

/**
 * Injects side-by-side one-click "导出 Word" and "导出 MD" pill buttons right next to
 * Gemini's Deep Research / Canvas export trigger — bound specifically to that trigger's panel!
 */
function injectQuickDirectExportButtons() {
  if (!quickButtonEnabled) {
    document.querySelectorAll('.drw-quick-export-group').forEach((el) => el.remove());
    return;
  }

  if (!findCanvasEditorElement()) return;

  const triggers = document.querySelectorAll(
    'button[data-test-id="export-menu-button"], share-button[data-test-id="consolidated-share-button"]'
  );

  triggers.forEach((trigger) => {
    const parent = trigger.parentElement;
    if (!parent || parent.querySelector('.drw-quick-export-group')) return;

    const group = document.createElement('div');
    group.className = 'drw-quick-export-group';

    const wordBtn = document.createElement('button');
    wordBtn.type = 'button';
    wordBtn.className = 'drw-quick-export-btn drw-quick-export-btn--word';
    wordBtn.title = t('toolbarWordHint', undefined, '一键本地导出为 Word（无需 Google Docs，零延迟）');
    wordBtn.innerHTML = `${WORD_SVG}<span>${t('toolbarWordLabel', undefined, '导出 Word')}</span>`;
    wordBtn.addEventListener('click', async (e) => {
      e.stopPropagation();
      e.preventDefault();
      await exportCanvasAs('docx', wordBtn);
    });

    const mdBtn = document.createElement('button');
    mdBtn.type = 'button';
    mdBtn.className = 'drw-quick-export-btn drw-quick-export-btn--md';
    mdBtn.title = t('toolbarMdHint', undefined, '一键本地导出为 Markdown (.md)');
    mdBtn.innerHTML = `${MD_SVG}<span>${t('toolbarMdLabel', undefined, '导出 MD')}</span>`;
    mdBtn.addEventListener('click', async (e) => {
      e.stopPropagation();
      e.preventDefault();
      await exportCanvasAs('md', mdBtn);
    });

    group.append(wordBtn, mdBtn);
    trigger.insertAdjacentElement('beforebegin', group);
  });
}

function attachTriggerListeners() {
  const recordPanel = (btn) => {
    const panel = findPanelRoot(btn);
    if (panel) lastClickedPanelRoot = panel;
  };

  // Legacy Canvas share button
  document
    .querySelectorAll('share-button[data-test-id="consolidated-share-button"] button[data-test-id="share-button"]')
    .forEach((btn) => {
      if (btn.dataset.drwLegacyBound) return;
      btn.dataset.drwLegacyBound = 'true';
      btn.addEventListener('click', () => {
        recordPanel(btn);
        setTimeout(populateLegacyExportMenu, 100);
      });
    });

  // Luminous Canvas share button
  Array.from(
    document.querySelectorAll('[data-test-id="consolidated-share-button"] button, [data-test-id="consolidated-share-button"]')
  )
    .filter(isLuminousShareTrigger)
    .forEach((btn) => {
      if (btn.dataset.drwLumiBound) return;
      btn.dataset.drwLumiBound = 'true';
      btn.addEventListener('click', () => {
        recordPanel(btn);
        setTimeout(populateLuminousExportMenu, 100);
      });
    });

  // Deep Research export menu button
  document
    .querySelectorAll('button[data-test-id="export-menu-button"], [data-test-id="export-menu-button"] button')
    .forEach((btn) => {
      if (btn.dataset.drwExportBound) return;
      btn.dataset.drwExportBound = 'true';
      btn.addEventListener('click', () => {
        lastDeepResearchExportClickAt = Date.now();
        recordPanel(btn);
        setTimeout(() => {
          populateLuminousExportMenu();
          populateLegacyExportMenu();
        }, 100);
      });
    });
}

export async function initCanvasInjector() {
  const settings = await getSettings();
  quickButtonEnabled = settings.showQuickExportButton !== false;

  if (typeof chrome !== 'undefined' && chrome.storage?.onChanged) {
    chrome.storage.onChanged.addListener((changes) => {
      if (changes.showQuickExportButton) {
        quickButtonEnabled = changes.showQuickExportButton.newValue !== false;
        injectQuickDirectExportButtons();
      }
    });
  }

  scanCanvasUI();
}

export function scanCanvasUI() {
  attachTriggerListeners();
  injectQuickDirectExportButtons();

  if (document.querySelector('.mat-mdc-menu-panel .mat-mdc-menu-content')) {
    populateLegacyExportMenu();
  }
  if (queryLuminousExportMenus().length > 0) {
    populateLuminousExportMenu();
  }
}
