/**
 * Gemini Single-Message Action Bar & More Menu Injector
 * Injects BOTH "保存为 Word" and "保存为 Markdown" icon buttons right after the Copy button
 * under every Gemini response, using direct DOM -> AST for lossless Word export.
 */

import { getSettings } from '../shared/settings.js';
import { encodeHtmlEntities, t } from '../shared/utils.js';
import { extractGeminiDomToAst, serializeAstToMarkdown } from './extractGemini.js';
import { showToast } from './notifications.js';

const WORD_ICON_SVG = `<svg viewBox="0 0 24 24" fill="currentColor" width="19" height="19" aria-hidden="true"><path d="M14,2H6A2,2 0 0,0 4,4V20A2,2 0 0,0 6,22H18A2,2 0 0,0 20,20V8L14,2M18,20H6V4H13V9H18V20M7,12H9L10,16.5L11.2,12H12.8L14,16.5L15,12H17L15,19H13.2L12,14.5L10.8,19H9L7,12Z"/></svg>`;
const MD_ICON_SVG = `<svg viewBox="0 0 24 24" fill="currentColor" width="19" height="19" aria-hidden="true"><path d="M20.56 18H3.44C2.65 18 2 17.37 2 16.59V7.41C2 6.63 2.65 6 3.44 6H20.56C21.35 6 22 6.63 22 7.41V16.59C22 17.37 21.35 18 20.56 18M6.81 15.19V11.53L8.73 13.88L10.65 11.53V15.19H12.58V8.81H10.65L8.73 11.16L6.81 8.81H4.89V15.19H6.81M19.69 12H17.77V8.81H15.85V12H13.92L16.81 15.28L19.69 12Z"/></svg>`;

let activeMessageContainer = null;
let activeTooltip = null;
let tooltipHideTimer = null;

function locateTurnContainer(element) {
  const direct = element.closest(
    'model-response, user-query, [data-message-author-role="assistant"], article[data-author], article[data-turn], .response-container'
  );
  if (direct) return direct;

  let node = element.parentElement;
  let candidate = null;
  while (node && node !== document.body) {
    // Stop before climbing into a container that holds multiple responses
    if (node.querySelectorAll('model-response, message-content').length > 1) {
      return candidate;
    }
    const text = (node.textContent || '').replace(/\s+/g, ' ').trim();
    if (text.includes('Gemini 说') || text.includes('Gemini said')) {
      candidate = node;
    }
    if (candidate && (text.includes('你说') || text.includes('You said'))) {
      return candidate;
    }
    node = node.parentElement;
  }
  return candidate;
}

function extractMessagePayload(messageContainer) {
  if (!messageContainer) return null;
  const contentEl =
    messageContainer.querySelector('.model-response-text message-content') ||
    messageContainer.querySelector('structured-content-container.model-response-text message-content') ||
    messageContainer.querySelector('message-content');

  if (contentEl) {
    const blocks = extractGeminiDomToAst(contentEl);
    const markdown = serializeAstToMarkdown(blocks);
    return { blocks, markdown };
  }

  const clone = messageContainer.cloneNode(true);
  clone
    .querySelectorAll(
      'button, svg, menu, [role="menu"], textarea, input, .drw-msg-btn-group, [aria-hidden="true"]'
    )
    .forEach((el) => el.remove());
  const blocks = extractGeminiDomToAst(clone);
  const markdown = serializeAstToMarkdown(blocks);
  return { blocks, markdown };
}

async function handleExportMessage(messageContainer, format, sourceButton) {
  const payload = extractMessagePayload(messageContainer);
  if (!payload || !payload.markdown || !payload.markdown.trim()) {
    showToast(t('toastEmptyExtract', undefined, '未能提取该回复内容'), 'error');
    return;
  }

  const settings = await getSettings();
  const blocks = [...payload.blocks];
  if (settings.appendChatUrl) {
    const srcLabel = t('footerChatSource', undefined, '来源对话');
    blocks.push({
      type: 'paragraph',
      children: [
        {
          type: 'em',
          children: [
            { type: 'text', text: `${srcLabel}: ` },
            { type: 'link', href: window.location.href, children: [{ type: 'text', text: window.location.href }] },
          ],
        },
      ],
    });
  }

  const markdown = serializeAstToMarkdown(blocks);

  document.dispatchEvent(
    new CustomEvent(format === 'md' ? 'drw:export-md' : 'drw:export-word', {
      detail: {
        blocks,
        content: markdown,
        sourceButton,
      },
    })
  );
}

function showTooltip(anchor, text) {
  hideTooltip(true);
  const panel = document.createElement('div');
  panel.className = 'drw-tooltip-panel';
  panel.innerHTML = `<div class="drw-tooltip-surface">${encodeHtmlEntities(text)}</div>`;
  document.body.appendChild(panel);

  const aRect = anchor.getBoundingClientRect();
  const pRect = panel.getBoundingClientRect();
  const top = Math.min(window.innerHeight - pRect.height - 8, Math.max(8, aRect.bottom + 6));
  const left = Math.min(
    window.innerWidth - pRect.width - 8,
    Math.max(8, aRect.left + aRect.width / 2 - pRect.width / 2)
  );
  panel.style.top = `${top + window.scrollY}px`;
  panel.style.left = `${left + window.scrollX}px`;
  activeTooltip = panel;
}

function hideTooltip(immediate = false) {
  clearTimeout(tooltipHideTimer);
  if (!activeTooltip) return;
  const panel = activeTooltip;
  activeTooltip = null;
  if (immediate) {
    panel.remove();
  } else {
    tooltipHideTimer = setTimeout(() => panel.remove(), 80);
  }
}

function attachTooltip(anchor, text) {
  anchor.addEventListener('mouseenter', () => showTooltip(anchor, text));
  anchor.addEventListener('focus', () => showTooltip(anchor, text));
  anchor.addEventListener('mouseleave', () => hideTooltip());
  anchor.addEventListener('blur', () => hideTooltip());
  anchor.addEventListener('click', () => hideTooltip(true), true);
}

function injectButtonsAfter(copyBtn) {
  const wordLabel = t('btnExportWord', undefined, '保存为 Word');
  const mdLabel = t('btnExportMd', undefined, '保存为 Markdown');

  const group = document.createElement('span');
  group.className = 'drw-msg-btn-group';

  const makeIconBtn = (label, svg, format, testId) => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'drw-icon-btn';
    btn.setAttribute('aria-label', label);
    btn.setAttribute('data-test-id', testId);
    btn.innerHTML = svg;
    attachTooltip(btn, label);
    btn.addEventListener('click', async (e) => {
      e.stopPropagation();
      e.preventDefault();
      const container = locateTurnContainer(btn);
      await handleExportMessage(container, format, btn);
    });
    return btn;
  };

  group.append(
    makeIconBtn(wordLabel, WORD_ICON_SVG, 'docx', 'drw-docx-button'),
    makeIconBtn(mdLabel, MD_ICON_SVG, 'md', 'drw-md-button')
  );

  const copyWrapper = copyBtn.closest('copy-button') || copyBtn.closest('gem-icon-button') || copyBtn;
  copyWrapper.insertAdjacentElement('afterend', group);
}

function injectMarkdownIntoMoreMenu() {
  if (!activeMessageContainer) return;
  const menus = document.querySelectorAll('.mat-mdc-menu-panel .mat-mdc-menu-content, gem-menu[role="menu"], [role="menu"]');

  menus.forEach((menu) => {
    if (menu.querySelector('.drw-menu-md-button')) return;

    const targetAnchor =
      menu.querySelector('gem-menu-item[data-test-id="export-to-docs-button"]') ||
      menu.querySelector('button[aria-label*="Google 文档"], button[aria-label*="Google Docs"]') ||
      menu.querySelector('button[aria-label*="Gmail"]');

    if (!targetAnchor) return;

    const label = t('btnExportMd', undefined, '保存为 Markdown');
    let mdItem;
    if (targetAnchor.tagName === 'GEM-MENU-ITEM') {
      mdItem = targetAnchor.cloneNode(true);
      mdItem.classList.add('drw-menu-md-button', 'drw-gemini-menu-item');
      mdItem.setAttribute('data-test-id', 'drw-md-button');
      mdItem.removeAttribute('jslog');
      const icon = mdItem.querySelector('mat-icon');
      if (icon) {
        icon.setAttribute('fonticon', 'article');
        icon.setAttribute('data-mat-icon-name', 'article');
        icon.textContent = '';
      }
      const lbl =
        mdItem.querySelector('.label span') ||
        mdItem.querySelector('.label-container span span') ||
        mdItem.querySelector('span');
      if (lbl) lbl.textContent = label;
    } else {
      mdItem = document.createElement('button');
      mdItem.type = 'button';
      mdItem.className = `${targetAnchor.getAttribute('class') || 'mat-mdc-menu-item'} drw-menu-md-button drw-gemini-menu-item`;
      mdItem.setAttribute('role', 'menuitem');
      mdItem.innerHTML = `<span class="mat-mdc-menu-item-text">${encodeHtmlEntities(label)}</span>`;
    }

    targetAnchor.insertAdjacentElement('beforebegin', mdItem);

    mdItem.addEventListener('click', async (e) => {
      e.stopPropagation();
      e.preventDefault();
      const targetMsg = activeMessageContainer;
      await handleExportMessage(targetMsg, 'md', mdItem);
      const backdrop = document.querySelector('.cdk-overlay-backdrop');
      if (backdrop) backdrop.click();
    });
  });
}

export function scanMessageActionBars() {
  const containers = document.querySelectorAll('.buttons-container-v2, [class*="buttons-container"]');
  containers.forEach((container) => {
    const copyBtn = container.querySelector(
      'copy-button button[data-test-id="copy-button"], copy-button button[aria-label*="复制"], copy-button button[aria-label*="Copy"]'
    );
    if (copyBtn && !container.querySelector('.drw-msg-btn-group')) {
      injectButtonsAfter(copyBtn);
    }

    const moreBtn = container.querySelector('[data-test-id="more-menu-button"] button, button[data-test-id="more-menu-button"]');
    if (moreBtn && !moreBtn.dataset.drwMoreBound) {
      moreBtn.dataset.drwMoreBound = 'true';
      moreBtn.addEventListener('click', () => {
        activeMessageContainer = locateTurnContainer(moreBtn);
        setTimeout(injectMarkdownIntoMoreMenu, 100);
      });
    }
  });

  const copyButtons = document.querySelectorAll(
    'button[aria-label="复制"], button[aria-label="Copy"], button[aria-label*="复制回复"], button[aria-label*="Copy response"]'
  );
  copyButtons.forEach((copyBtn) => {
    if (copyBtn.closest('.mat-mdc-menu-panel, gem-menu, [role="menu"]')) return;
    const msg = locateTurnContainer(copyBtn);
    if (!msg) return;
    const row = copyBtn.closest('.buttons-container-v2') || copyBtn.parentElement?.parentElement || copyBtn.parentElement;
    if (!row || row.querySelector('.drw-msg-btn-group')) return;
    injectButtonsAfter(copyBtn);
  });
}
