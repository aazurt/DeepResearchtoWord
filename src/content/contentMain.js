/**
 * DeepResearchtoWord Content Script Entry Point for https://gemini.google.com/*
 * Uses direct DOM -> AST -> DOCX compilation (no lossy Markdown round-trip!)
 * and a single throttled MutationObserver to avoid adding lag to Gemini.
 */

import { compileAstToDocx } from '../docx/astToDocx.js';
import { convertMarkdownToDocx } from '../docx/markdownToDocx.js';
import { getSettings } from '../shared/settings.js';
import { composeExportFilename, t, triggerBlobDownload } from '../shared/utils.js';
import { resolveWebPreviewsInAst } from './captureWebPreview.js';
import { initFormulaCopy, scanGeminiMathElements } from './copyMath.js';
import { collectCitationMap, findCanvasEditorElement, readReportTitle } from './extractGemini.js';
import { exportCanvasAs, initCanvasInjector, scanCanvasUI } from './injectCanvas.js';
import {
  buildConversationExport,
  collectChatTurns,
  initConversationInjector,
  scanConversationMenu,
  toggleSelectionMode,
} from './injectConversation.js';
import { scanMessageActionBars } from './injectMessage.js';
import { scanSharePageButtons } from './injectShare.js';
import { dismissToast, showToast } from './notifications.js';

function setButtonBusy(btn, busy) {
  if (!btn || !(btn instanceof Element)) return;
  if (busy) {
    btn.setAttribute('disabled', 'true');
    btn.style.opacity = '0.55';
    btn.style.pointerEvents = 'none';
  } else {
    btn.removeAttribute('disabled');
    btn.style.opacity = '';
    btn.style.pointerEvents = '';
  }
}

async function handleExportDocxEvent(event) {
  const { blocks = null, content = '', documentTitle = null, sourceButton = null } = event.detail || {};
  if ((!Array.isArray(blocks) || blocks.length === 0) && (!content || !content.trim())) {
    showToast(t('toastEmptyExtract', undefined, '未能提取到有效内容'), 'error');
    return;
  }

  setButtonBusy(sourceButton, true);
  let loadingToast = showToast(t('toastBuildingWord', undefined, '正在本地生成 Word 文档...'), 'loading', 60000);

  try {
    const settings = await getSettings();
    const filenameBase = composeExportFilename(content, {
      title: documentTitle,
      fallbackPrefix: 'Gemini_DeepResearch',
    });

    // Capture any Gemini <web-preview> / <iframe> interactive charts into crisp PNGs before compiling DOCX
    if (Array.isArray(blocks) && blocks.length > 0) {
      const capturedCharts = await resolveWebPreviewsInAst(blocks, (idx, total) => {
        dismissToast(loadingToast);
        loadingToast = showToast(`正在截取第 ${idx}/${total} 张高清图表，请勿切换标签页...`, 'loading', 60000);
      });
      if (capturedCharts > 0) {
        dismissToast(loadingToast);
        loadingToast = showToast(t('toastBuildingWord', undefined, '正在打包 Word 文档...'), 'loading', 60000);
      }
    }

    const opts = {
      stylePreset: settings.stylePreset,
      fontFamily: settings.fontFamily,
      lineSpacingMode: settings.lineSpacingMode,
      showPageNumbers: settings.showPageNumbers,
      stripHorizontalRules: settings.stripHorizontalRules,
      stripEmoji: settings.stripEmoji,
      preserveLineBreaks: settings.preserveLineBreaks,
      plainTextNumbering: settings.plainTextNumbering,
      documentTitle: documentTitle || filenameBase,
    };

    // Prefer lossless direct AST compilation when available!
    const { blob, stats } =
      Array.isArray(blocks) && blocks.length > 0
        ? await compileAstToDocx(blocks, opts)
        : await convertMarkdownToDocx(content, opts);

    console.info('[DeepResearchtoWord] Export complete:', {
      title: documentTitle,
      imagesEmbedded: stats?.images || 0,
      hyperlinks: stats?.hyperlinks || 0,
    });

    triggerBlobDownload(blob, `${filenameBase}.docx`);
    dismissToast(loadingToast);
    const shortTitle = documentTitle ? `：《${documentTitle.slice(0, 24)}${documentTitle.length > 24 ? '…' : ''}》` : '';
    const imgNote = stats?.images > 0 ? `（含 ${stats.images} 张图片）` : '';
    showToast(`${t('toastWordReady', undefined, '已成功保存为 Word 文档')}${shortTitle}${imgNote}`, 'success', 3500);
  } catch (err) {
    console.error('[DeepResearchtoWord] DOCX generation failed:', err);
    dismissToast(loadingToast);
    showToast(`${t('toastWordError', undefined, '导出 Word 失败')}: ${err.message}`, 'error', 4500);
  } finally {
    setButtonBusy(sourceButton, false);
  }
}

function handleExportMarkdownEvent(event) {
  const { content, documentTitle = null } = event.detail || {};
  if (!content || !content.trim()) {
    showToast(t('toastEmptyExtract', undefined, '未能提取到有效内容'), 'error');
    return;
  }

  const filenameBase = composeExportFilename(content, {
    title: documentTitle,
    fallbackPrefix: 'Gemini_DeepResearch',
  });
  const blob = new Blob([content], { type: 'text/markdown;charset=utf-8' });
  triggerBlobDownload(blob, `${filenameBase}.md`);
  const shortTitle = documentTitle ? `：《${documentTitle.slice(0, 26)}${documentTitle.length > 26 ? '…' : ''}》` : '';
  showToast(`${t('toastMdReady', undefined, '已成功保存为 Markdown 文件')}${shortTitle}`, 'success', 2800);
}

let scanScheduled = false;
let lastScanAt = 0;
const SCAN_INTERVAL_MS = 280;

function runAllScans() {
  scanScheduled = false;
  lastScanAt = Date.now();
  try {
    scanCanvasUI();
    scanMessageActionBars();
    scanConversationMenu();
    scanSharePageButtons();
    scanGeminiMathElements();
  } catch (err) {
    console.debug('[DeepResearchtoWord] Scan error:', err);
  }
}

function scheduleScan() {
  if (scanScheduled) return;
  const elapsed = Date.now() - lastScanAt;
  const delay = elapsed >= SCAN_INTERVAL_MS ? 60 : SCAN_INTERVAL_MS - elapsed;
  scanScheduled = true;
  setTimeout(runAllScans, delay);
}

function initPopupMessageBridge() {
  if (typeof chrome === 'undefined' || !chrome.runtime?.onMessage) return;

  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (message?.action === 'getPageStatus') {
      const editorEl = findCanvasEditorElement();
      const hasCanvas = Boolean(editorEl);
      const canvasTitle = hasCanvas ? readReportTitle(editorEl) : null;
      const turnCount = collectChatTurns().length;
      const sourceCount = hasCanvas ? collectCitationMap(editorEl).size : 0;
      sendResponse({
        success: true,
        hasCanvas,
        canvasTitle,
        turnCount,
        sourceCount,
        url: window.location.href,
      });
      return false;
    }

    if (message?.action === 'exportCanvas') {
      const format = message.format === 'md' ? 'md' : 'docx';
      exportCanvasAs(format).then((ok) => sendResponse({ success: ok }));
      return true;
    }

    if (message?.action === 'exportConversation') {
      const format = message.format === 'md' ? 'md' : 'docx';
      if (message.selectMode) {
        toggleSelectionMode(format).then(() => sendResponse({ success: true }));
        return true;
      }

      getSettings().then((settings) => {
        const { title, blocks, markdown, turnCount } = buildConversationExport(
          false,
          settings.appendChatUrl === true
        );
        if (!turnCount || !markdown) {
          showToast(t('toastNoChat', undefined, '未检测到可导出的对话内容'), 'error');
          sendResponse({ success: false });
          return;
        }
        document.dispatchEvent(
          new CustomEvent(format === 'md' ? 'drw:export-md' : 'drw:export-word', {
            detail: { blocks, content: markdown, documentTitle: title },
          })
        );
        sendResponse({ success: true });
      });
      return true;
    }

    return false;
  });
}

async function bootstrap() {
  if (window.__drwInitialized) return;
  window.__drwInitialized = true;

  document.addEventListener('drw:export-word', handleExportDocxEvent);
  document.addEventListener('drw:export-md', handleExportMarkdownEvent);

  await Promise.all([initFormulaCopy(), initCanvasInjector()]);
  initConversationInjector();
  initPopupMessageBridge();

  const observer = new MutationObserver(() => scheduleScan());
  observer.observe(document.body, { childList: true, subtree: true });

  setTimeout(runAllScans, 600);
}

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', bootstrap);
} else {
  bootstrap();
}
