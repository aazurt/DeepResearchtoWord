/**
 * DeepResearchtoWord Popup Script
 * - Inspects active Gemini tab and enables one-click export even if Gemini UI lags
 * - Manages all user settings in chrome.storage.sync
 * - Runs 100% local Markdown -> Word (.docx) conversion in the Manual Convert tab
 */

import { convertMarkdownToDocx } from '../docx/markdownToDocx.js';
import { DEFAULT_SETTINGS, getSettings, saveSettings } from '../shared/settings.js';
import { composeExportFilename, triggerBlobDownload } from '../shared/utils.js';

let activeGeminiTabId = null;
let saveToastTimer = null;

function showSavedToast(text = '设置已保存') {
  const el = document.getElementById('saveToast');
  if (!el) return;
  el.textContent = text;
  el.classList.add('show');
  clearTimeout(saveToastTimer);
  saveToastTimer = setTimeout(() => el.classList.remove('show'), 1400);
}

function initTabs() {
  const btns = document.querySelectorAll('.tab-btn');
  const panels = document.querySelectorAll('.tab-panel');
  btns.forEach((btn) => {
    btn.addEventListener('click', () => {
      btns.forEach((b) => b.classList.remove('active'));
      panels.forEach((p) => p.classList.remove('active'));
      btn.classList.add('active');
      const target = document.getElementById(btn.dataset.tab);
      if (target) target.classList.add('active');
    });
  });
}

async function detectActiveGeminiTab() {
  const dot = document.getElementById('statusDot');
  const titleEl = document.getElementById('statusTitle');
  const subEl = document.getElementById('statusSub');
  const btnCanvasWord = document.getElementById('btnExportCanvasWord');
  const btnCanvasMd = document.getElementById('btnExportCanvasMd');
  const btnSelectChat = document.getElementById('btnSelectChatWord');
  const btnAllChat = document.getElementById('btnExportAllChatWord');
  const btnSelectChatMd = document.getElementById('btnSelectChatMd');
  const btnAllChatMd = document.getElementById('btnExportAllChatMd');

  try {
    const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
    if (!tab?.id || !tab.url || !tab.url.startsWith('https://gemini.google.com/')) {
      dot.className = 'status-dot warn';
      titleEl.textContent = '当前不是 Gemini 页面';
      subEl.textContent = '打开 gemini.google.com 的 Deep Research 或对话页面即可一键导出，或使用「手动转换」标签页';
      return;
    }

    activeGeminiTabId = tab.id;
    let status = null;
    try {
      status = await chrome.tabs.sendMessage(tab.id, { action: 'getPageStatus' });
    } catch {
      // Content script might not have been injected yet if page was open before install
      try {
        await chrome.scripting.insertCSS({ target: { tabId: tab.id }, files: ['content/gemini.css'] });
        await chrome.scripting.executeScript({ target: { tabId: tab.id }, files: ['content/content.js'] });
        await new Promise((r) => setTimeout(r, 250));
        status = await chrome.tabs.sendMessage(tab.id, { action: 'getPageStatus' });
      } catch {
        status = null;
      }
    }

    if (!status?.success) {
      dot.className = 'status-dot warn';
      titleEl.textContent = '请刷新一下 Gemini 页面';
      subEl.textContent = '首次安装后刷新一次当前 Gemini 标签页即可连接';
      return;
    }

    dot.className = 'status-dot ready';

    if (status.hasCanvas) {
      const reportTitle = status.canvasTitle || 'Deep Research / Canvas 报告';
      titleEl.textContent = `已检测到报告：${reportTitle.slice(0, 34)}${reportTitle.length > 34 ? '…' : ''}`;
      subEl.textContent =
        status.sourceCount > 0
          ? `检测到 ${status.sourceCount} 条参考来源 · 可一键本地导出为 Word`
          : '已就绪 · 点击下方按钮即可本地生成 Word 文档';
      btnCanvasWord.disabled = false;
      btnCanvasMd.disabled = false;
    } else {
      titleEl.textContent = '已连接 Gemini 页面';
      subEl.textContent =
        status.turnCount > 0
          ? `当前未打开 Deep Research 侧栏 · 检测到 ${status.turnCount} 条对话记录`
          : '请先打开一份 Deep Research 报告或对话';
    }

    if (status.turnCount > 0) {
      btnSelectChat.disabled = false;
      btnAllChat.disabled = false;
      btnSelectChatMd.disabled = false;
      btnAllChatMd.disabled = false;
    }
  } catch (err) {
    dot.className = 'status-dot warn';
    titleEl.textContent = '无法检测当前标签页';
    subEl.textContent = err?.message || '';
  }
}

function bindQuickActions() {
  const sendToTab = async (payload, closeAfter = false) => {
    if (!activeGeminiTabId) return;
    try {
      await chrome.tabs.sendMessage(activeGeminiTabId, payload);
      if (closeAfter) window.close();
    } catch (err) {
      showSavedToast(`发送失败: ${err.message}`);
    }
  };

  document.getElementById('btnExportCanvasWord').addEventListener('click', () => {
    sendToTab({ action: 'exportCanvas', format: 'docx' }, true);
  });

  document.getElementById('btnExportCanvasMd').addEventListener('click', () => {
    sendToTab({ action: 'exportCanvas', format: 'md' }, true);
  });

  document.getElementById('btnSelectChatWord').addEventListener('click', () => {
    sendToTab({ action: 'exportConversation', format: 'docx', selectMode: true }, true);
  });

  document.getElementById('btnExportAllChatWord').addEventListener('click', () => {
    sendToTab({ action: 'exportConversation', format: 'docx', selectMode: false }, true);
  });

  document.getElementById('btnSelectChatMd').addEventListener('click', () => {
    sendToTab({ action: 'exportConversation', format: 'md', selectMode: true }, true);
  });

  document.getElementById('btnExportAllChatMd').addEventListener('click', () => {
    sendToTab({ action: 'exportConversation', format: 'md', selectMode: false }, true);
  });
}

async function initSettingsBindings() {
  const settings = await getSettings();

  const quickPreset = document.getElementById('quickStylePreset');
  const stylePreset = document.getElementById('stylePreset');
  quickPreset.value = settings.stylePreset;
  stylePreset.value = settings.stylePreset;

  const syncPreset = async (val) => {
    quickPreset.value = val;
    stylePreset.value = val;
    await saveSettings({ stylePreset: val });
    showSavedToast();
  };
  quickPreset.addEventListener('change', (e) => syncPreset(e.target.value));
  stylePreset.addEventListener('change', (e) => syncPreset(e.target.value));

  const quickFont = document.getElementById('quickFontFamily');
  const fontFamily = document.getElementById('fontFamily');
  quickFont.value = settings.fontFamily || 'yahei';
  fontFamily.value = settings.fontFamily || 'yahei';

  const syncFont = async (val) => {
    quickFont.value = val;
    fontFamily.value = val;
    await saveSettings({ fontFamily: val });
    showSavedToast();
  };
  quickFont.addEventListener('change', (e) => syncFont(e.target.value));
  fontFamily.addEventListener('change', (e) => syncFont(e.target.value));

  const lineSpacingSelect = document.getElementById('lineSpacingMode');
  if (lineSpacingSelect) {
    lineSpacingSelect.value = settings.lineSpacingMode || 'normal';
    lineSpacingSelect.addEventListener('change', async (e) => {
      await saveSettings({ lineSpacingMode: e.target.value });
      showSavedToast();
    });
  }

  const checkboxIds = [
    'showQuickExportButton',
    'includeReferences',
    'includeUnusedReferences',
    'appendChatUrl',
    'showPageNumbers',
    'stripHorizontalRules',
    'stripEmoji',
    'preserveLineBreaks',
    'plainTextNumbering',
    'mathClickToCopy',
  ];

  checkboxIds.forEach((id) => {
    const el = document.getElementById(id);
    if (!el) return;
    el.checked = Boolean(settings[id] ?? DEFAULT_SETTINGS[id]);
    el.addEventListener('change', async () => {
      await saveSettings({ [id]: el.checked });
      showSavedToast();
    });
  });

  const timeoutInput = document.getElementById('historyScrollSeconds');
  timeoutInput.value = settings.historyScrollSeconds || 4;
  timeoutInput.addEventListener('change', async () => {
    const clamped = Math.min(10, Math.max(3, parseInt(timeoutInput.value, 10) || 4));
    timeoutInput.value = clamped;
    await saveSettings({ historyScrollSeconds: clamped });
    showSavedToast();
  });

  const formatRadios = document.querySelectorAll('input[name="mathCopyMode"]');
  formatRadios.forEach((radio) => {
    radio.checked = radio.value === (settings.mathCopyMode || 'mathml');
    radio.addEventListener('change', async () => {
      if (radio.checked) {
        await saveSettings({ mathCopyMode: radio.value });
        showSavedToast();
      }
    });
  });
}

function initManualConverter() {
  const titleInput = document.getElementById('manualTitle');
  const mdInput = document.getElementById('markdownInput');
  const convertBtn = document.getElementById('btnManualConvert');
  const clearBtn = document.getElementById('btnManualClear');
  const statusEl = document.getElementById('manualStatus');

  convertBtn.addEventListener('click', async () => {
    const md = mdInput.value.trim();
    if (!md) {
      statusEl.className = 'inline-status err';
      statusEl.textContent = '请先粘贴 Markdown 文本';
      return;
    }

    convertBtn.disabled = true;
    statusEl.className = 'inline-status';
    statusEl.textContent = '正在本地生成 Word 文档...';

    try {
      const settings = await getSettings();
      const customTitle = titleInput.value.trim() || null;
      const filenameBase = composeExportFilename(md, {
        title: customTitle,
        fallbackPrefix: 'Markdown_Document',
      });

      const { blob, stats } = await convertMarkdownToDocx(md, {
        stylePreset: settings.stylePreset,
        fontFamily: settings.fontFamily,
        lineSpacingMode: settings.lineSpacingMode,
        showPageNumbers: settings.showPageNumbers,
        stripHorizontalRules: settings.stripHorizontalRules,
        stripEmoji: settings.stripEmoji,
        preserveLineBreaks: settings.preserveLineBreaks,
        plainTextNumbering: settings.plainTextNumbering,
        documentTitle: customTitle || filenameBase,
      });

      triggerBlobDownload(blob, `${filenameBase}.docx`);
      statusEl.className = 'inline-status ok';
      const mathTotal = stats.mathBlocks + stats.mathInlines;
      statusEl.textContent = `已下载 ${filenameBase}.docx` + (mathTotal > 0 ? `（含 ${mathTotal} 个原生公式）` : '');
    } catch (err) {
      statusEl.className = 'inline-status err';
      statusEl.textContent = `转换失败: ${err.message}`;
    } finally {
      convertBtn.disabled = false;
    }
  });

  clearBtn.addEventListener('click', () => {
    titleInput.value = '';
    mdInput.value = '';
    statusEl.textContent = '';
  });
}

document.addEventListener('DOMContentLoaded', async () => {
  initTabs();
  bindQuickActions();
  initManualConverter();
  await initSettingsBindings();
  await detectActiveGeminiTab();
});
