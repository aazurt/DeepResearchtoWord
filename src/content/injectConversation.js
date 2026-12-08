/**
 * Gemini Full Conversation Export Menu & Turn-Selection Mode
 * Produces BOTH Document AST (lossless Word export) and Markdown (.md).
 */

import { getSettings } from '../shared/settings.js';
import { t } from '../shared/utils.js';
import { extractGeminiDomToAst, serializeAstToMarkdown } from './extractGemini.js';
import { showToast } from './notifications.js';

let isHeaderMenuClicked = false;
let headerMenuButtonTestId = '';
let lastHeaderMenuClickAt = 0;

let isSelectionMode = false;
let selectedFormat = 'docx';
let currentConversationId = parseChatIdFromUrl();

const TRIGGER_SELECTOR = [
  '[data-test-id="conversation-actions-menu-icon-button"]',
  '[data-test-id="actions-menu-button"]',
  '[data-test-id="share-and-export-menu-button"]',
  'conversation-actions-icon',
  'conversation-actions-icon [gemmenutrigger]',
  'conversation-actions-icon button[aria-label*="对话操作菜单"]',
].join(',');

const PIN_ACTION_SELECTOR = '[data-test-id="pin-button"], [data-test-id="unpin-button"]';

function parseChatIdFromUrl() {
  const parts = window.location.pathname.split('/').filter(Boolean);
  return parts[parts.length - 1] || '';
}

function isInsideSidebar(el) {
  return !!el?.closest?.('side-navigation-v2, bard-sidenav, bard-sidenav-container, side-navigation-content');
}

function isMessageActionTrigger(menuBtn) {
  if (menuBtn.closest('model-response, user-query, [data-message-author-role], article[data-author], article[data-turn]')) {
    return true;
  }
  let node = menuBtn.parentElement;
  let depth = 0;
  while (node && node !== document.body && depth < 8) {
    if (node.matches('header, nav, mat-toolbar, [role="banner"]')) return false;
    if (node.querySelector('copy-button, [data-test-id="copy-button"], [data-test-id="more-menu-button"]')) {
      return true;
    }
    node = node.parentElement;
    depth++;
  }
  return false;
}

function isTopBarMenuTrigger(menuBtn) {
  if (!menuBtn || isInsideSidebar(menuBtn)) return false;
  const testId = menuBtn.dataset?.testId || '';
  if (testId === 'share-and-export-menu-button' && isMessageActionTrigger(menuBtn)) return false;
  return (
    !!menuBtn.closest('conversation-actions-icon') ||
    testId === 'conversation-actions-menu-icon-button' ||
    testId === 'actions-menu-button' ||
    testId === 'share-and-export-menu-button'
  );
}

function hasRecentHeaderClick() {
  return isHeaderMenuClicked && Date.now() - lastHeaderMenuClickAt < 1800;
}

function hasConversationMenuItems(menu) {
  return (
    !!menu?.querySelector?.('[data-test-id="share-button"]') &&
    !!menu.querySelector(PIN_ACTION_SELECTOR) &&
    !!menu.querySelector('[data-test-id="rename-button"], [data-test-id="delete-button"]')
  );
}

function isTopBarActionsMenu(menu) {
  if (!menu) return false;
  if (menu.matches?.('gem-menu[panelclass="share-dropdown-menu"]')) {
    return isHeaderMenuClicked && headerMenuButtonTestId === 'share-and-export-menu-button';
  }
  if (
    isInsideSidebar(menu) ||
    menu.closest('mat-card[data-test-id="card-container"], uploader, toolbox-drawer, .simplified-input-menu')
  ) {
    return false;
  }
  if (menu.closest('.mat-mdc-menu-panel.conversation-actions-menu, .mat-mdc-menu-panel.conversation-actions-menu-panel')) {
    return true;
  }
  return hasConversationMenuItems(menu);
}

function findOpenConversationMenu() {
  const panel = document.querySelector(
    '.mat-mdc-menu-panel.conversation-actions-menu .mat-mdc-menu-content, .mat-mdc-menu-panel.conversation-actions-menu-panel .mat-mdc-menu-content'
  );
  if (panel && hasRecentHeaderClick()) return panel;

  const roleMenus = Array.from(document.querySelectorAll('[role="menu"]'));
  return roleMenus.find((m) => !m.querySelector('.drw-menu-md-button') && isTopBarActionsMenu(m)) || null;
}

function createMenuItemFromAnchor(anchor, fontIcon, label, cls, value) {
  if (anchor.tagName === 'GEM-MENU-ITEM') {
    const item = anchor.cloneNode(true);
    item.classList.add(cls, 'drw-gemini-menu-item');
    item.setAttribute('value', value);
    item.setAttribute('leadingicon', fontIcon);
    item.setAttribute('data-test-id', `drw-${value}-btn`);
    item.removeAttribute('jslog');
    item.removeAttribute('data-active');
    item.querySelector('gem-menu-item-content')?.classList.remove('active');
    const icon = item.querySelector('mat-icon');
    if (icon) {
      icon.setAttribute('fonticon', fontIcon);
      icon.setAttribute('data-mat-icon-name', fontIcon);
      icon.textContent = '';
    }
    const labelEl =
      item.querySelector('.label span') ||
      item.querySelector('.label-container span span') ||
      item.querySelector('span');
    if (labelEl) labelEl.textContent = label;
    return item;
  }

  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = `${anchor.getAttribute('class') || 'mat-mdc-menu-item mat-focus-indicator'} ${cls} drw-gemini-menu-item`;
  btn.setAttribute('role', 'menuitem');
  btn.setAttribute('tabindex', '0');
  btn.innerHTML = `<span class="mat-mdc-menu-item-text"><span class="menu-text">${label}</span></span>`;
  return btn;
}

export function scanConversationMenu() {
  const newConvId = parseChatIdFromUrl();
  if (newConvId !== currentConversationId) {
    currentConversationId = newConvId;
    if (isSelectionMode) exitSelectionMode();
  }

  const menu = findOpenConversationMenu();
  if (!menu || menu.querySelector('.drw-export-full-word')) return;

  const anchor =
    menu.querySelector(PIN_ACTION_SELECTOR) ||
    menu.querySelector('[data-test-id="share-button"]') ||
    menu.firstElementChild;
  if (!anchor) return;

  const isGemMenu = anchor.tagName === 'GEM-MENU-ITEM';
  const wordBtn = createMenuItemFromAnchor(
    anchor,
    'docs',
    t('btnExportWord', undefined, '保存为 Word'),
    'drw-export-full-word',
    'word'
  );
  const mdBtn = createMenuItemFromAnchor(
    anchor,
    'article',
    t('btnExportMd', undefined, '保存为 Markdown'),
    'drw-export-full-md',
    'markdown'
  );

  anchor.after(wordBtn, mdBtn);

  const closeMenu = () => {
    const backdrop = document.querySelector('.cdk-overlay-backdrop');
    if (backdrop) backdrop.click();
  };

  wordBtn.addEventListener('click', async (e) => {
    e.stopPropagation();
    if (!isGemMenu) closeMenu();
    await toggleSelectionMode('docx');
  });

  mdBtn.addEventListener('click', async (e) => {
    e.stopPropagation();
    if (!isGemMenu) closeMenu();
    await toggleSelectionMode('md');
  });
}

export function collectChatTurns() {
  const direct = Array.from(document.querySelectorAll('user-query, model-response'));
  if (direct.length) return direct;

  const headings = Array.from(document.querySelectorAll('h1, h2, h3, [role="heading"]')).filter((el) =>
    /^(你说|Gemini 说|You said|Gemini said)\b/i.test((el.textContent || '').replace(/\s+/g, ' ').trim())
  );

  const turns = [];
  const seen = new Set();
  headings.forEach((h) => {
    const txt = (h.textContent || '').trim();
    const role = /^(你说|You said)/i.test(txt) ? 'user' : 'assistant';
    const opposite = role === 'user' ? /^(Gemini 说|Gemini said)/i : /^(你说|You said)/i;
    let node = h;
    let candidate = h.parentElement || h;
    while (node.parentElement && node.parentElement !== document.body) {
      const parent = node.parentElement;
      const pText = (parent.textContent || '').replace(/\s+/g, ' ').trim();
      if (opposite.test(pText)) break;
      candidate = parent;
      node = parent;
    }
    if (candidate && !seen.has(candidate)) {
      seen.add(candidate);
      candidate.dataset.drwAuthor = role;
      turns.push(candidate);
    }
  });

  return turns.sort((a, b) => (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_PRECEDING ? 1 : -1));
}

function resolveTurnAuthor(turn) {
  if (turn.tagName === 'USER-QUERY') return 'user';
  if (turn.tagName === 'MODEL-RESPONSE') return 'assistant';
  return turn.dataset.drwAuthor || 'assistant';
}

function normalizeTitle(rawTitle) {
  return String(rawTitle || '')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/\s*[-–—|]\s*(?:Google\s*)?Gemini\s*$/i, '')
    .trim();
}

export function buildConversationExport(onlySelected = false, includeLink = false) {
  const turns = collectChatTurns();
  let title = document.querySelector('[data-test-id="conversation-title"]')?.textContent?.trim() || document.title;
  title = normalizeTitle(title);
  if (!title || /^(?:Google\s*)?Gemini$/i.test(title)) {
    title = t('fallbackChatTitle', undefined, 'Gemini 对话');
  }

  const blocks = [
    { type: 'heading', depth: 1, children: [{ type: 'text', text: title }] },
  ];

  const selectedTurns = turns.filter((turn) => {
    if (!onlySelected) return true;
    const cb = turn.querySelector('.drw-turn-checkbox');
    return cb && cb.checked;
  });

  const hasUser = selectedTurns.some((tEl) => resolveTurnAuthor(tEl) === 'user');
  const hasAssistant = selectedTurns.some((tEl) => resolveTurnAuthor(tEl) === 'assistant');
  const showRoleHeaders = hasUser && hasAssistant;

  for (const turn of selectedTurns) {
    const role = resolveTurnAuthor(turn);
    if (role === 'user') {
      const textEl = turn.querySelector('.query-text') || turn;
      if (showRoleHeaders) {
        blocks.push({
          type: 'paragraph',
          children: [{ type: 'strong', children: [{ type: 'text', text: t('speakerUser', undefined, '用户') }] }],
        });
      }
      blocks.push(...extractGeminiDomToAst(textEl));
    } else {
      const contentEl =
        turn.querySelector('.model-response-text message-content') ||
        turn.querySelector('structured-content-container.model-response-text message-content') ||
        turn.querySelector('message-content') ||
        turn;
      if (showRoleHeaders) {
        blocks.push({
          type: 'paragraph',
          children: [{ type: 'strong', children: [{ type: 'text', text: t('speakerModel', undefined, 'Gemini') }] }],
        });
      }
      blocks.push(...extractGeminiDomToAst(contentEl));
      if (showRoleHeaders) {
        blocks.push({ type: 'hr' });
      }
    }
  }

  if (includeLink) {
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
  return { title, blocks, markdown, turnCount: selectedTurns.length };
}

function findHistoryScroller() {
  return (
    document.querySelector('infinite-scroller[data-test-id="chat-history-container"]') ||
    document.querySelector('[data-test-id="chat-history-container"]') ||
    document.querySelector('infinite-scroller.chat-history') ||
    document.querySelector('.chat-history')
  );
}

async function scrollToLoadChatHistory() {
  const turns = collectChatTurns();
  if (turns.length <= 10) return;

  const settings = await getSettings();
  const timeoutMs = Math.min(10, Math.max(3, Number(settings.historyScrollSeconds) || 4)) * 1000;

  const scroller = findHistoryScroller();
  if (!scroller) return;

  for (let attempt = 0; attempt < 30; attempt++) {
    const beforeCount = collectChatTurns().length;
    const beforeHeight = scroller.scrollHeight;
    scroller.scrollTo({ top: 0, behavior: 'auto' });
    scroller.dispatchEvent(new Event('scroll', { bubbles: true }));

    const changed = await new Promise((resolve) => {
      const start = Date.now();
      const timer = setInterval(() => {
        if (collectChatTurns().length !== beforeCount || scroller.scrollHeight !== beforeHeight) {
          clearInterval(timer);
          resolve(true);
        } else if (Date.now() - start >= timeoutMs) {
          clearInterval(timer);
          resolve(false);
        }
      }, 150);
    });

    if (!changed) break;
    await new Promise((r) => setTimeout(r, 400));
  }
}

function handleTurnClick(e) {
  if (e.target.closest('.drw-turn-checkbox-wrap')) return;
  const cb = this.querySelector('.drw-turn-checkbox');
  if (cb) {
    cb.checked = !cb.checked;
    refreshSelectedCounter();
  }
}

function refreshSelectedCounter() {
  const turns = collectChatTurns();
  turns.forEach((turn) => {
    const cb = turn.querySelector('.drw-turn-checkbox');
    if (cb) turn.classList.toggle('is-selected', cb.checked);
  });

  const all = Array.from(document.querySelectorAll('.drw-turn-checkbox'));
  const selectedCount = all.filter((cb) => cb.checked).length;

  const bar = document.querySelector('.drw-selection-bar');
  if (!bar) return;

  const countEl = bar.querySelector('.drw-bar-count');
  if (countEl) {
    countEl.textContent = t('pickerSelectedCount', [String(selectedCount)], `已选择 ${selectedCount} 项`);
  }

  bar.querySelector('.sel-all')?.classList.toggle('is-active', all.length > 0 && all.every((cb) => cb.checked));
  const users = all.filter((cb) => cb.dataset.role === 'user');
  bar.querySelector('.sel-user')?.classList.toggle('is-active', users.length > 0 && users.every((cb) => cb.checked));
  const assistants = all.filter((cb) => cb.dataset.role === 'assistant');
  bar
    .querySelector('.sel-assistant')
    ?.classList.toggle('is-active', assistants.length > 0 && assistants.every((cb) => cb.checked));

  const confirmBtn = bar.querySelector('.sel-confirm');
  if (confirmBtn) confirmBtn.disabled = selectedCount === 0;
}

export function exitSelectionMode() {
  isSelectionMode = false;
  document.body.classList.remove('drw-selection-mode');
  document.querySelectorAll('.drw-turn-checkbox-wrap').forEach((el) => el.remove());
  document.querySelectorAll('.drw-gemini-turn').forEach((el) => {
    el.removeEventListener('click', handleTurnClick);
    el.classList.remove('drw-gemini-turn', 'is-selected');
  });
  document.querySelector('.drw-selection-bar')?.remove();
}

export async function toggleSelectionMode(format = 'docx') {
  if (isSelectionMode) {
    exitSelectionMode();
    return;
  }

  isSelectionMode = true;
  selectedFormat = format;

  let bar = document.querySelector('.drw-selection-bar');
  if (bar) bar.remove();
  bar = document.createElement('div');
  bar.className = 'drw-selection-bar is-loading';
  bar.innerHTML = `<span class="drw-bar-loading">${t('pickerLoading', undefined, '正在加载对话...')}</span>`;
  (document.querySelector('chat-window') || document.body).appendChild(bar);

  await scrollToLoadChatHistory();
  if (!isSelectionMode) return;

  document.body.classList.add('drw-selection-mode');
  const turns = collectChatTurns();
  turns.forEach((turn, idx) => {
    if (turn.querySelector('.drw-turn-checkbox-wrap')) return;
    const role = resolveTurnAuthor(turn);
    const wrap = document.createElement('div');
    wrap.className = 'drw-turn-checkbox-wrap';
    wrap.innerHTML = `<input type="checkbox" class="drw-turn-checkbox" data-index="${idx}" data-role="${role}" checked>`;
    wrap.querySelector('input').addEventListener('change', refreshSelectedCounter);

    turn.classList.add('drw-gemini-turn', 'is-selected');
    turn.prepend(wrap);
    turn.addEventListener('click', handleTurnClick);
  });

  bar.classList.remove('is-loading');
  bar.classList.add('is-active');
  const confirmLabel =
    selectedFormat === 'md'
      ? t('pickerConfirmMd', undefined, '导出 Markdown')
      : t('pickerConfirmWord', undefined, '导出 Word');
  bar.innerHTML = `
    <span class="drw-bar-count"></span>
    <button type="button" class="drw-bar-btn drw-bar-btn--secondary sel-all">${t('pickerAll', undefined, '全选')}</button>
    <button type="button" class="drw-bar-btn drw-bar-btn--secondary sel-user">${t('pickerQuestions', undefined, '全选问题')}</button>
    <button type="button" class="drw-bar-btn drw-bar-btn--secondary sel-assistant">${t('pickerReplies', undefined, '全选回答')}</button>
    <button type="button" class="drw-bar-btn drw-bar-btn--primary sel-confirm">${confirmLabel}</button>
    <button type="button" class="drw-bar-btn drw-bar-btn--secondary sel-cancel">${t('pickerCancel', undefined, '取消')}</button>
  `;

  bar.querySelector('.sel-all').addEventListener('click', () => {
    const cbs = Array.from(document.querySelectorAll('.drw-turn-checkbox'));
    const allChecked = cbs.every((cb) => cb.checked);
    cbs.forEach((cb) => (cb.checked = !allChecked));
    refreshSelectedCounter();
  });

  bar.querySelector('.sel-user').addEventListener('click', () => {
    const cbs = Array.from(document.querySelectorAll('.drw-turn-checkbox[data-role="user"]'));
    const allChecked = cbs.every((cb) => cb.checked);
    cbs.forEach((cb) => (cb.checked = !allChecked));
    refreshSelectedCounter();
  });

  bar.querySelector('.sel-assistant').addEventListener('click', () => {
    const cbs = Array.from(document.querySelectorAll('.drw-turn-checkbox[data-role="assistant"]'));
    const allChecked = cbs.every((cb) => cb.checked);
    cbs.forEach((cb) => (cb.checked = !allChecked));
    refreshSelectedCounter();
  });

  bar.querySelector('.sel-confirm').addEventListener('click', async () => {
    const settings = await getSettings();
    const { title, blocks, markdown, turnCount } = buildConversationExport(true, settings.appendChatUrl === true);
    if (!turnCount || !markdown) {
      showToast(t('toastSelectOne', undefined, '请至少选择一条对话'), 'error');
      return;
    }

    document.dispatchEvent(
      new CustomEvent(selectedFormat === 'md' ? 'drw:export-md' : 'drw:export-word', {
        detail: { blocks, content: markdown, documentTitle: title },
      })
    );
    exitSelectionMode();
  });

  bar.querySelector('.sel-cancel').addEventListener('click', exitSelectionMode);
  refreshSelectedCounter();
}

export function initConversationInjector() {
  document.addEventListener(
    'click',
    (e) => {
      if (isInsideSidebar(e.target)) {
        isHeaderMenuClicked = false;
        headerMenuButtonTestId = '';
        lastHeaderMenuClickAt = 0;
      }
      const btn = e.target?.closest?.(TRIGGER_SELECTOR);
      if (btn) {
        if (!isTopBarMenuTrigger(btn)) {
          isHeaderMenuClicked = false;
          return;
        }
        isHeaderMenuClicked = true;
        headerMenuButtonTestId = btn.dataset?.testId || '';
        lastHeaderMenuClickAt = Date.now();
        setTimeout(scanConversationMenu, 100);
      }
    },
    true
  );
}
