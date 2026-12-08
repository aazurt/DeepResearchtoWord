/**
 * Unified Gemini DOM Extractor
 * Provides:
 *  1. Strict visible-panel scoping (fixes exporting wrong/cached Deep Research report!)
 *  2. Direct Gemini Live DOM -> Document AST (for 100% faithful Word .docx export without Markdown round-trip loss)
 *  3. Clean Gemini Live DOM -> Markdown (for .md export)
 */

import { t } from '../shared/utils.js';

const SKIP_INTERNAL_TAGS = new Set([
  'SOURCES-CAROUSEL-INLINE',
  'SOURCES-LIST',
  'SOURCES-ACCORDION',
  'PROCESSING-STATE',
  'SENSITIVE-MEMORIES-BANNER',
  'MESSAGE-ACTIONS',
  'BARD-MESSAGES-ACTIONS',
  'DEEP-RESEARCH-SOURCE-LISTS',
]);

const PANEL_ROOT_SELECTORS = [
  'deep-research-immersive-panel',
  'immersive-panel',
  'extended-response-panel',
  '[data-test-id="immersive-panel"]',
  'immersive-editor',
  'deep-research-panel',
  '.immersive-panel-container',
  '.extended-response-container',
].join(',');

const EDITOR_SELECTORS = [
  '#extended-response-markdown-content',
  'immersive-editor[data-test-id="docs-block"] .ProseMirror',
  '.docs-content .ProseMirror',
  'deep-research-immersive-panel .markdown',
  'immersive-panel .ProseMirror',
  'immersive-panel .markdown',
  'extended-response-panel .markdown',
];

/**
 * Strictly verify an element is rendered and visible in the current viewport/layout.
 */
export function isElementVisible(el) {
  if (!el || !el.isConnected) return false;
  if (el.closest?.('[aria-hidden="true"], .cdk-visually-hidden')) return false;

  const style = window.getComputedStyle(el);
  if (style.display === 'none' || style.visibility === 'hidden' || parseFloat(style.opacity) === 0) {
    return false;
  }

  const rect = el.getBoundingClientRect();
  if (rect.width < 30 || rect.height < 30) return false;

  // Check if completely pushed off-screen horizontally (e.g. collapsed side drawer)
  if (rect.right <= 0 || rect.left >= window.innerWidth) return false;

  // Walk up ancestors to catch opacity:0 or collapsed height:0/width:0 overflow:hidden containers
  let parent = el.parentElement;
  for (let depth = 0; depth < 8 && parent && parent !== document.body; depth++) {
    const pStyle = window.getComputedStyle(parent);
    if (pStyle.display === 'none' || pStyle.visibility === 'hidden' || parseFloat(pStyle.opacity) === 0) {
      return false;
    }
    if (pStyle.overflow === 'hidden' || pStyle.overflow === 'clip') {
      const pRect = parent.getBoundingClientRect();
      if (pRect.width < 30 || pRect.height < 30) return false;
    }
    parent = parent.parentElement;
  }

  return true;
}

function visibleViewportArea(el) {
  const rect = el.getBoundingClientRect();
  const xOverlap = Math.max(0, Math.min(rect.right, window.innerWidth) - Math.max(rect.left, 0));
  const yOverlap = Math.max(0, Math.min(rect.bottom, window.innerHeight) - Math.max(rect.top, 0));
  return xOverlap * yOverlap;
}

/**
 * Find the enclosing Canvas / Deep Research panel root from a trigger or editor node.
 */
export function findPanelRoot(node) {
  if (!node || typeof node.closest !== 'function') return null;
  return node.closest(PANEL_ROOT_SELECTORS) || null;
}

/**
 * Find the EXACT currently active & visible Deep Research / Canvas editor element.
 * If `contextNode` (e.g. the clicked export button or active panel) is supplied,
 * searches inside that exact panel first before falling back to visible viewport scoring.
 */
export function findCanvasEditorElement(contextNode = null) {
  const queryEditorsIn = (root) => {
    const seen = new Set();
    const results = [];
    for (const sel of EDITOR_SELECTORS) {
      const nodes = root.querySelectorAll(sel);
      nodes.forEach((n) => {
        if (!seen.has(n) && n.textContent && n.textContent.trim().length > 0) {
          seen.add(n);
          results.push(n);
        }
      });
    }
    return results;
  };

  // 1. If triggered from inside a specific panel, prefer a visible editor in THAT exact panel
  if (contextNode) {
    const panel = findPanelRoot(contextNode) || (contextNode.matches?.(PANEL_ROOT_SELECTORS) ? contextNode : null);
    if (panel) {
      const panelEditors = queryEditorsIn(panel);
      const visibleInPanel = panelEditors.filter(isElementVisible);
      if (visibleInPanel.length > 0) {
        return pickBestEditor(visibleInPanel);
      }
      if (panelEditors.length > 0) {
        return panelEditors[panelEditors.length - 1];
      }
    }
  }

  // 2. Global search: strictly prefer VISIBLE editors on screen
  const allEditors = queryEditorsIn(document);
  const visibleEditors = allEditors.filter(isElementVisible);
  if (visibleEditors.length > 0) {
    return pickBestEditor(visibleEditors);
  }

  return null;
}

function pickBestEditor(candidates) {
  if (candidates.length === 1) return candidates[0];

  // Filter out editors that are ancestors/descendants of another candidate (keep the more specific one)
  const deduped = candidates.filter(
    (el) => !candidates.some((other) => other !== el && el.contains(other))
  );

  // Score by: inside immersive panel (+1e9), visible viewport area, then DOM order (later = newer)
  let best = deduped[0];
  let bestScore = -1;

  deduped.forEach((el, idx) => {
    const inImmersive = el.closest(PANEL_ROOT_SELECTORS) ? 1e9 : 0;
    const area = visibleViewportArea(el);
    const rect = el.getBoundingClientRect();
    // Side panels on Gemini appear on the right half; slight tie-breaker for larger/later
    const score = inImmersive + area + rect.width * 10 + idx;
    if (score > bestScore) {
      bestScore = score;
      best = el;
    }
  });

  return best;
}

/**
 * Extract the title of the SPECIFIC active Deep Research / Canvas report.
 */
export function readReportTitle(editorOrContext = null) {
  const editor =
    editorOrContext && editorOrContext.matches?.(EDITOR_SELECTORS.join(','))
      ? editorOrContext
      : findCanvasEditorElement(editorOrContext);

  if (editor) {
    const h1 = editor.querySelector('h1[data-path-to-node="0"], h1');
    if (h1?.textContent?.trim()) return h1.textContent.trim();

    const panel = findPanelRoot(editor);
    if (panel) {
      const panelTitle = panel.querySelector(
        '[data-test-id="immersive-panel-title"], .title-text, h1, header h2'
      );
      if (panelTitle?.textContent?.trim()) return panelTitle.textContent.trim();
    }
  }

  return null;
}

/**
 * Find the `deep-research-source-lists` element belonging to the active editor/panel.
 */
function findSourceListsContainer(editorEl = null) {
  if (editorEl) {
    const panel = findPanelRoot(editorEl);
    if (panel) {
      const local = panel.querySelector('deep-research-source-lists');
      if (local) return local;
    }
    // Sometimes source-lists is a sibling inside the parent wrapper
    let parent = editorEl.parentElement;
    for (let depth = 0; depth < 6 && parent && parent !== document.body; depth++) {
      const local = parent.querySelector('deep-research-source-lists');
      if (local) return local;
      parent = parent.parentElement;
    }
  }

  const all = Array.from(document.querySelectorAll('deep-research-source-lists'));
  const visible = all.filter(isElementVisible);
  if (visible.length > 0) return visible[visible.length - 1];
  return all.length > 0 ? all[all.length - 1] : null;
}

export function collectCitationMap(editorEl = null) {
  const sourceMap = new Map();
  const container = findSourceListsContainer(editorEl);
  if (!container) return sourceMap;

  const usedSourcesDiv = container.querySelector('.source-list.used-sources') || container;
  const items = usedSourcesDiv.querySelectorAll('browse-web-item');

  items.forEach((item, index) => {
    const linkEl = item.querySelector('a[href]');
    const url = linkEl?.getAttribute('href');
    if (!url) return;

    const domain = item.querySelector('.display-name')?.textContent?.trim() || '';
    const title = item.querySelector('.sub-title')?.textContent?.trim() || '';
    const sourceIndex = index + 1;

    sourceMap.set(sourceIndex, {
      displayIndex: sourceIndex,
      url,
      domain,
      title,
    });
  });

  return sourceMap;
}

function extractUnusedSources(editorEl = null) {
  const container = findSourceListsContainer(editorEl);
  if (!container) return [];
  const unusedDiv = container.querySelector('.source-list.unused-sources');
  if (!unusedDiv) return [];

  const sources = [];
  unusedDiv.querySelectorAll('browse-web-item a[href]').forEach((linkEl) => {
    const url = linkEl.getAttribute('href');
    if (!url || url.includes('#:~:text=')) return;
    const domain = linkEl.querySelector('.display-name')?.textContent?.trim() || '';
    const title = linkEl.querySelector('.sub-title')?.textContent?.trim() || '';
    if (!sources.some((s) => s.url === url)) {
      sources.push({ url, domain, title });
    }
  });
  return sources;
}

function extractMathLatex(el) {
  const attr = el.getAttribute('data-math');
  if (attr && attr.trim()) return attr.trim();
  const src = el.querySelector('.math-src');
  if (src?.textContent?.trim()) return src.textContent.trim();
  const ann = el.querySelector('annotation[encoding="application/x-tex"]');
  if (ann?.textContent?.trim()) return ann.textContent.trim();
  return '';
}

function shouldSkipElement(node) {
  if (node.nodeType !== Node.ELEMENT_NODE) return false;

  // Never skip a meaningful media element (e.g. Gemini puts aria-hidden="true" on <img> inside a labeled <button>)
  const tag = node.tagName.toUpperCase();
  if (tag === 'IMG' || tag === 'CANVAS' || tag === 'PICTURE') {
    if (node.style?.display === 'none') return true;
    return false;
  }

  if (
    node.classList?.contains('cdk-visually-hidden') ||
    node.style?.display === 'none' ||
    node.getAttribute('aria-hidden') === 'true'
  ) {
    // Even if a wrapper has aria-hidden, don't drop it if it contains a visible image/chart
    if (node.getAttribute('aria-hidden') === 'true' && node.style?.display !== 'none') {
      const hasMedia = node.querySelector?.('img, canvas, picture');
      if (hasMedia) return false;
    }
    return true;
  }
  if (SKIP_INTERNAL_TAGS.has(node.tagName)) return true;

  if (
    node.classList?.contains('code-block-decoration') ||
    node.classList?.contains('table-footer') ||
    node.getAttribute('class')?.includes('code-block-decoration') ||
    node.classList?.contains('image-controls') ||
    node.classList?.contains('overlay-controls') ||
    node.classList?.contains('download-button')
  ) {
    return true;
  }

  if (node.tagName === 'CODE-BLOCK') {
    const header = node.querySelector('.code-block-decoration');
    const hasAnalysisLabel =
      header && (header.textContent.includes('显示代码') || header.textContent.includes('代码输出'));
    const isAnalysis =
      node.querySelector('.toggle-code, [data-test-id="toggle-code-button"]') || hasAnalysisLabel;
    if (isAnalysis) return true;
  }

  return false;
}

function detectTextAlign(el) {
  if (!el || el.nodeType !== Node.ELEMENT_NODE) return undefined;
  const inlineAlign = el.style?.textAlign;
  if (inlineAlign === 'center' || inlineAlign === 'right') return inlineAlign;
  const alignAttr = el.getAttribute?.('align');
  if (alignAttr === 'center' || alignAttr === 'right') return alignAttr;
  return undefined;
}

function resolveAbsoluteUrl(rawUrl) {
  if (!rawUrl || typeof rawUrl !== 'string') return '';
  const trimmed = rawUrl.trim();
  if (!trimmed) return '';
  if (/^(?:data:|blob:|https?:)/i.test(trimmed)) return trimmed;
  try {
    return new URL(trimmed, window.location.href).href;
  } catch {
    return trimmed;
  }
}

function pickUrlFromSrcset(srcset) {
  if (!srcset || typeof srcset !== 'string') return '';
  const parts = srcset
    .split(',')
    .map((s) => s.trim().split(/\s+/)[0])
    .filter(Boolean);
  return parts[parts.length - 1] || '';
}

function tryCaptureImgToDataUrl(imgEl) {
  try {
    if (!imgEl.complete || !imgEl.naturalWidth || !imgEl.naturalHeight) return null;
    const canvas = document.createElement('canvas');
    canvas.width = imgEl.naturalWidth;
    canvas.height = imgEl.naturalHeight;
    const ctx = canvas.getContext('2d');
    ctx.drawImage(imgEl, 0, 0);
    const dataUrl = canvas.toDataURL('image/png');
    if (dataUrl && dataUrl.startsWith('data:image/png;base64,')) {
      return dataUrl;
    }
  } catch {
    // Tainted cross-origin canvas — caller will fetch via content-script / background worker
  }
  return null;
}

function getImageNodePayload(imgEl) {
  if (!imgEl || imgEl.tagName !== 'IMG') return null;
  // NOTE: Do NOT exclude `button`! Gemini wraps report & generated images inside <button class="image-button">!
  if (imgEl.closest?.('mat-icon, browse-web-item, source-footnote, message-actions, .buttons-container-v2, .avatar, .favicon')) {
    return null;
  }

  const rawSrc =
    imgEl.currentSrc ||
    imgEl.src ||
    imgEl.getAttribute('src') ||
    imgEl.dataset?.src ||
    imgEl.getAttribute('data-src') ||
    imgEl.getAttribute('data-original') ||
    pickUrlFromSrcset(imgEl.getAttribute('srcset')) ||
    '';
  const originalSrc = resolveAbsoluteUrl(rawSrc);
  if (!originalSrc || /favicon|s2\/favicons/i.test(originalSrc)) return null;

  const rect = imgEl.getBoundingClientRect?.() || { width: 0, height: 0 };
  const w = imgEl.naturalWidth || Math.round(rect.width) || imgEl.width || 0;
  const h = imgEl.naturalHeight || Math.round(rect.height) || imgEl.height || 0;
  if (w > 0 && w <= 36 && h > 0 && h <= 36) return null;

  const enclosingBtn = imgEl.closest?.('button');
  if (enclosingBtn) {
    const bRect = enclosingBtn.getBoundingClientRect?.() || { width: 0, height: 0 };
    if (bRect.width > 0 && bRect.width <= 48 && bRect.height > 0 && bRect.height <= 48) {
      return null;
    }
  }

  const inlineDataUrl = tryCaptureImgToDataUrl(imgEl);

  return {
    type: 'image',
    src: inlineDataUrl || originalSrc,
    originalUrl: originalSrc,
    alt: imgEl.getAttribute('alt') || enclosingBtn?.getAttribute('aria-label') || '',
    widthPx: w || 0,
    heightPx: h || 0,
  };
}

function getCanvasChartPayload(canvasEl) {
  if (!canvasEl || canvasEl.tagName !== 'CANVAS') return null;
  if (canvasEl.closest?.('mat-icon, .katex, message-actions, .buttons-container-v2')) return null;
  const rect = canvasEl.getBoundingClientRect?.() || { width: 0, height: 0 };
  const w = Math.round(rect.width || canvasEl.width || 0);
  const h = Math.round(rect.height || canvasEl.height || 0);
  if (w < 60 || h < 40) return null;
  try {
    const dataUrl = canvasEl.toDataURL('image/png');
    if (dataUrl && dataUrl.startsWith('data:image/png;base64,')) {
      return { type: 'image', src: dataUrl, alt: canvasEl.getAttribute('aria-label') || '图表', widthPx: w, heightPx: h };
    }
  } catch {
    // Tainted canvas
  }
  return null;
}

function getSvgChartPayload(svgEl) {
  if (!svgEl || svgEl.tagName.toUpperCase() !== 'SVG') return null;
  if (svgEl.closest?.('mat-icon, .katex, .math-inline, .math-block, source-footnote, browse-web-item, message-actions, .buttons-container-v2')) {
    return null;
  }
  const rect = svgEl.getBoundingClientRect?.() || { width: 0, height: 0 };
  const w = Math.round(rect.width || 0);
  const h = Math.round(rect.height || 0);
  if (w < 80 || h < 50) return null;

  try {
    const clone = svgEl.cloneNode(true);
    clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
    clone.setAttribute('xmlns:xlink', 'http://www.w3.org/1999/xlink');
    if (!clone.getAttribute('width')) clone.setAttribute('width', String(w));
    if (!clone.getAttribute('height')) clone.setAttribute('height', String(h));
    if (!clone.getAttribute('viewBox')) clone.setAttribute('viewBox', `0 0 ${w} ${h}`);

    const xml = new XMLSerializer().serializeToString(clone);
    const encoded = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(xml);
    return { type: 'image', src: encoded, alt: svgEl.getAttribute('aria-label') || '图表', widthPx: w, heightPx: h };
  } catch {
    return null;
  }
}

function getBgImagePayload(el) {
  if (!el || el.nodeType !== Node.ELEMENT_NODE) return null;
  if (el.querySelector?.('img, svg, canvas')) return null;
  const style = window.getComputedStyle?.(el);
  const bg = style?.backgroundImage || '';
  const m = bg.match(/^url\(["']?([^"')]+)["']?\)$/i);
  if (!m) return null;
  const src = resolveAbsoluteUrl(m[1]);
  if (!src || /favicon/i.test(src)) return null;
  const rect = el.getBoundingClientRect?.() || { width: 0, height: 0 };
  if (rect.width < 80 || rect.height < 60) return null;
  return {
    type: 'image',
    src,
    alt: el.getAttribute('aria-label') || '',
    widthPx: Math.round(rect.width),
    heightPx: Math.round(rect.height),
  };
}

function getChildNodesIncludingShadow(node) {
  const list = [];
  if (node.shadowRoot) {
    node.shadowRoot.childNodes.forEach((n) => list.push(n));
  }
  node.childNodes.forEach((n) => list.push(n));
  return list;
}

function hasVisibleInlineContent(inlines) {
  return inlines.some((n) => {
    if (!n) return false;
    if (n.type === 'text') return n.text.trim().length > 0;
    if (n.type === 'break') return false;
    if (Array.isArray(n.children)) return hasVisibleInlineContent(n.children);
    return true;
  });
}

function trimEdgeBreaks(inlines) {
  const list = [...inlines];
  while (list.length && list[0].type === 'break') list.shift();
  while (list.length && list[list.length - 1].type === 'break') list.pop();
  return list;
}

/**
 * =========================================================================
 * DIRECT LIVE DOM -> UNIFIED DOCUMENT AST PARSER (for 100% faithful DOCX!)
 * =========================================================================
 */
export function extractGeminiDomToAst(container, options = {}) {
  const sourceIndexMap = options.sourceIndexMap || new Map();

  const extractInlinesFromNode = (node) => {
    const out = [];
    if (!node) return out;

    if (node.nodeType === Node.TEXT_NODE) {
      // Collapse raw source HTML newlines into single space unless inside pre
      const txt = node.textContent.replace(/\r?\n/g, ' ');
      if (txt) out.push({ type: 'text', text: txt });
      return out;
    }

    if (node.nodeType !== Node.ELEMENT_NODE || shouldSkipElement(node)) {
      return out;
    }

    const tag = node.tagName;

    if (tag === 'SOURCE-FOOTNOTE') {
      if (sourceIndexMap.size > 0) {
        const supEl = node.querySelector('sup[data-turn-source-index]');
        if (supEl) {
          const turnIdx = parseInt(supEl.getAttribute('data-turn-source-index'), 10);
          const info = sourceIndexMap.get(turnIdx);
          if (info) {
            out.push({ type: 'citation', index: info.displayIndex, anchor: `ref-${info.displayIndex}` });
          }
        }
      }
      return out;
    }

    if (node.classList?.contains('math-inline') || node.classList?.contains('math-block')) {
      const latex = extractMathLatex(node);
      if (latex) out.push({ type: 'mathInline', latex });
      return out;
    }

    if (tag === 'BR') {
      out.push({ type: 'break' });
      return out;
    }

    if (tag === 'IMG') {
      const imgNode = getImageNodePayload(node);
      if (imgNode) out.push(imgNode);
      return out;
    }

    if (tag === 'CANVAS') {
      const cNode = getCanvasChartPayload(node);
      if (cNode) out.push(cNode);
      return out;
    }

    if (tag.toUpperCase() === 'SVG') {
      const sNode = getSvgChartPayload(node);
      if (sNode) out.push(sNode);
      return out;
    }

    if (tag === 'BUTTON') {
      const mediaNodes = [];
      node.querySelectorAll('img').forEach((img) => {
        const p = getImageNodePayload(img);
        if (p) mediaNodes.push(p);
      });
      node.querySelectorAll('canvas').forEach((c) => {
        const p = getCanvasChartPayload(c);
        if (p) mediaNodes.push(p);
      });
      node.querySelectorAll('svg').forEach((s) => {
        const p = getSvgChartPayload(s);
        if (p) mediaNodes.push(p);
      });
      if (mediaNodes.length > 0) out.push(...mediaNodes);
      return out;
    }

    if (tag === 'PICTURE') {
      const imgEl = node.querySelector('img');
      const imgNode = getImageNodePayload(imgEl);
      if (imgNode) out.push(imgNode);
      return out;
    }

    if (tag === 'CODE' && !node.closest('pre')) {
      out.push({ type: 'code', text: node.textContent || '' });
      return out;
    }

    const collectChildren = () => {
      const children = [];
      getChildNodesIncludingShadow(node).forEach((c) => children.push(...extractInlinesFromNode(c)));
      return children;
    };

    if (tag === 'STRONG' || tag === 'B') {
      const children = collectChildren();
      if (children.length) out.push({ type: 'strong', children });
      return out;
    }

    if (tag === 'EM' || tag === 'I') {
      const children = collectChildren();
      if (children.length) out.push({ type: 'em', children });
      return out;
    }

    if (tag === 'U') {
      const children = collectChildren();
      if (children.length) out.push({ type: 'underline', children });
      return out;
    }

    if (tag === 'DEL' || tag === 'S' || tag === 'STRIKE') {
      const children = collectChildren();
      if (children.length) out.push({ type: 'del', children });
      return out;
    }

    if (tag === 'SUP') {
      const children = collectChildren();
      if (children.length) out.push({ type: 'sup', children });
      return out;
    }

    if (tag === 'SUB') {
      const children = collectChildren();
      if (children.length) out.push({ type: 'sub', children });
      return out;
    }

    if (tag === 'A') {
      const href = node.getAttribute('href');
      if (href && href.startsWith('#ref-')) return out;
      const children = collectChildren();
      if (href && children.length) {
        out.push({ type: 'link', href, children });
      } else {
        out.push(...children);
      }
      return out;
    }

    // Default inline container (span, response-element, etc.)
    out.push(...collectChildren());
    return out;
  };

  const extractBlocksFromElement = (el) => {
    const blocks = [];
    let inlineBuf = [];

    const flushInlines = (align) => {
      const trimmed = trimEdgeBreaks(inlineBuf);
      inlineBuf = [];
      if (hasVisibleInlineContent(trimmed)) {
        blocks.push({ type: 'paragraph', align, children: trimmed });
      }
    };

    const parseTable = (tableEl) => {
      const headers = [];
      const rows = [];

      const parseRow = (tr, forceHeader = false) => {
        const cells = [];
        tr.querySelectorAll(':scope > th, :scope > td').forEach((cellEl) => {
          const isHeader = forceHeader || cellEl.tagName === 'TH';
          const colSpan = Math.max(1, parseInt(cellEl.getAttribute('colspan') || '1', 10) || 1);
          const align = detectTextAlign(cellEl);
          const cellBlocks = extractBlocksFromElement(cellEl);
          cells.push({
            isHeader,
            colSpan,
            align,
            blocks: cellBlocks.length > 0 ? cellBlocks : [{ type: 'paragraph', children: [] }],
          });
        });
        return cells;
      };

      const thead = tableEl.querySelector(':scope > thead');
      if (thead) {
        thead.querySelectorAll(':scope > tr').forEach((tr) => {
          const row = parseRow(tr, true);
          if (row.length) headers.push(row);
        });
      }

      const tbody = tableEl.querySelector(':scope > tbody');
      const bodyTrs = tbody ? tbody.querySelectorAll(':scope > tr') : tableEl.querySelectorAll(':scope > tr');
      bodyTrs.forEach((tr, idx) => {
        const hasTh = tr.querySelector(':scope > th') !== null;
        if (headers.length === 0 && idx === 0 && hasTh) {
          const row = parseRow(tr, true);
          if (row.length) headers.push(row);
        } else {
          const row = parseRow(tr, false);
          if (row.length) rows.push(row);
        }
      });

      if (headers.length === 0 && rows.length > 0) {
        // Keep all rows as body or promote first row if Gemini rendered header inside tbody tds
        const firstRow = rows.shift();
        headers.push(firstRow.map((c) => ({ ...c, isHeader: true })));
      }

      if (headers.length || rows.length) {
        blocks.push({ type: 'table', headers, rows });
      }
    };

    const parseList = (listEl) => {
      const ordered = listEl.tagName === 'OL';
      const startAttr = parseInt(listEl.getAttribute('start') || '1', 10);
      const start = Number.isFinite(startAttr) ? startAttr : 1;
      const items = [];

      listEl.querySelectorAll(':scope > li').forEach((li) => {
        const itemBlocks = extractBlocksFromElement(li);
        if (itemBlocks.length > 0) {
          items.push({ blocks: itemBlocks });
        }
      });

      if (items.length > 0) {
        blocks.push({ type: 'list', ordered, start, items });
      }
    };

    const parsePre = (preEl) => {
      const codeEl = preEl.querySelector('code');
      let lang = '';
      if (codeEl) {
        const cls = Array.from(codeEl.classList).find((c) => c.startsWith('language-'));
        if (cls) lang = cls.replace('language-', '');
      }
      if (!lang) {
        const prev = preEl.previousElementSibling;
        if (prev?.classList?.contains('code-block-decoration')) {
          const langSpan = prev.querySelector('span:not(.mat-mdc-button-persistent-ripple)');
          if (langSpan) lang = langSpan.textContent.trim().toLowerCase();
        }
      }
      const text = (codeEl ? codeEl.textContent : preEl.textContent || '').replace(/\n$/, '');
      blocks.push({ type: 'code', lang, text });
    };

    const isBlockElement = (node) => {
      if (node.nodeType !== Node.ELEMENT_NODE) return false;
      const tag = node.tagName;
      if (node.classList?.contains('math-block')) return true;
      return [
        'H1', 'H2', 'H3', 'H4', 'H5', 'H6',
        'P', 'DIV', 'SECTION', 'ARTICLE', 'HEADER', 'MAIN',
        'UL', 'OL', 'TABLE', 'PRE', 'BLOCKQUOTE', 'HR',
        'FIGURE', 'FIGCAPTION', 'PICTURE', 'RESPONSE-ELEMENT', 'CODE-BLOCK', 'TABLE-BLOCK',
        'SINGLE-IMAGE', 'GENERATED-IMAGE', 'IMAGE-CAROUSEL', 'RESPONSE-IMAGE',
        'MEDIA-CONTAINER', 'WEB-IMAGE', 'IMMERSIVE-IMAGE', 'ATTACHMENT-CARD',
        'WEB-PREVIEW', 'IFRAME',
      ].includes(tag);
    };

    getChildNodesIncludingShadow(el).forEach((child) => {
      if (child.nodeType === Node.TEXT_NODE) {
        const txt = child.textContent.replace(/\r?\n/g, ' ');
        if (txt.trim() || inlineBuf.length > 0) {
          inlineBuf.push({ type: 'text', text: txt });
        }
        return;
      }

      if (child.nodeType !== Node.ELEMENT_NODE || shouldSkipElement(child)) {
        return;
      }

      const tag = child.tagName;

      // Block math
      if (child.classList?.contains('math-block')) {
        flushInlines();
        const latex = extractMathLatex(child);
        if (latex) blocks.push({ type: 'mathBlock', latex });
        return;
      }

      // Headings
      if (/^H[1-6]$/.test(tag)) {
        flushInlines();
        const depth = parseInt(tag[1], 10);
        const children = trimEdgeBreaks(extractInlinesFromNode(child));
        if (hasVisibleInlineContent(children)) {
          blocks.push({ type: 'heading', depth, children });
        }
        return;
      }

      if (tag === 'P') {
        flushInlines();
        // Check if paragraph wraps a block math or standalone image
        const nestedMathBlock = child.querySelector(':scope > .math-block');
        if (nestedMathBlock && child.childNodes.length === 1) {
          const latex = extractMathLatex(nestedMathBlock);
          if (latex) blocks.push({ type: 'mathBlock', latex });
          return;
        }
        const children = trimEdgeBreaks(extractInlinesFromNode(child));
        if (hasVisibleInlineContent(children)) {
          blocks.push({ type: 'paragraph', align: detectTextAlign(child), children });
        }
        return;
      }

      if (tag === 'HR') {
        flushInlines();
        blocks.push({ type: 'hr' });
        return;
      }

      if (tag === 'BLOCKQUOTE') {
        flushInlines();
        const inner = extractBlocksFromElement(child);
        if (inner.length) blocks.push({ type: 'blockquote', blocks: inner });
        return;
      }

      if (tag === 'TABLE') {
        flushInlines();
        parseTable(child);
        return;
      }

      if (tag === 'UL' || tag === 'OL') {
        flushInlines();
        parseList(child);
        return;
      }

      if (tag === 'PRE') {
        flushInlines();
        parsePre(child);
        return;
      }

      if (tag === 'IMG') {
        const imgNode = getImageNodePayload(child);
        if (imgNode) inlineBuf.push(imgNode);
        return;
      }

      if (tag === 'CANVAS') {
        flushInlines();
        const cNode = getCanvasChartPayload(child);
        if (cNode) blocks.push(cNode);
        return;
      }

      if (tag.toUpperCase() === 'SVG') {
        const sNode = getSvgChartPayload(child);
        if (sNode) {
          flushInlines();
          blocks.push(sNode);
        }
        return;
      }

      if (tag === 'BUTTON') {
        const mediaNodes = [];
        child.querySelectorAll('img').forEach((img) => {
          const p = getImageNodePayload(img);
          if (p) mediaNodes.push(p);
        });
        child.querySelectorAll('canvas').forEach((c) => {
          const p = getCanvasChartPayload(c);
          if (p) mediaNodes.push(p);
        });
        child.querySelectorAll('svg').forEach((s) => {
          const p = getSvgChartPayload(s);
          if (p) mediaNodes.push(p);
        });
        if (mediaNodes.length > 0) {
          flushInlines();
          blocks.push(...mediaNodes);
        }
        return;
      }

      if (tag === 'WEB-PREVIEW') {
        flushInlines();
        // Always record the <web-preview> host element even if its lazy <iframe> has not hydrated/expanded yet
        const rect = child.getBoundingClientRect?.() || { width: 0, height: 0 };
        const iframe = child.querySelector('iframe');
        if (rect.width >= 80 || iframe) {
          blocks.push({
            type: 'webPreview',
            element: child,
            alt: child.getAttribute('aria-label') || iframe?.getAttribute('title') || '交互式图表',
          });
        }
        return;
      }

      if (tag === 'IFRAME') {
        flushInlines();
        const rect = child.getBoundingClientRect?.() || { width: 0, height: 0 };
        if (rect.width >= 80 && rect.height >= 40) {
          blocks.push({
            type: 'webPreview',
            element: child,
            alt: child.getAttribute('title') || child.getAttribute('aria-label') || '嵌入式图表',
          });
        }
        return;
      }

      if (tag === 'PICTURE') {
        flushInlines();
        const imgNode = getImageNodePayload(child.querySelector('img'));
        if (imgNode) blocks.push(imgNode);
        return;
      }

      if (isBlockElement(child)) {
        flushInlines();
        const bgImg = getBgImagePayload(child);
        if (bgImg) {
          blocks.push(bgImg);
        }
        blocks.push(...extractBlocksFromElement(child));
        return;
      }

      // Inline element
      inlineBuf.push(...extractInlinesFromNode(child));
    });

    flushInlines(detectTextAlign(el));
    return blocks;
  };

  return extractBlocksFromElement(container);
}

/**
 * Build AST blocks for Deep Research reference sources.
 */
function buildSourcesAstBlocks(sourceIndexMap, unusedSources = []) {
  const blocks = [];

  if (sourceIndexMap && sourceIndexMap.size > 0) {
    blocks.push({
      type: 'heading',
      depth: 2,
      children: [{ type: 'text', text: t('sectionCitations', undefined, '参考来源') }],
    });

    const sorted = Array.from(sourceIndexMap.values()).sort((a, b) => a.displayIndex - b.displayIndex);
    for (const s of sorted) {
      const label = s.title || s.domain || s.url;
      const children = [
        { type: 'bookmark', name: `ref-${s.displayIndex}` },
        { type: 'text', text: `${s.displayIndex}. ` },
        { type: 'link', href: s.url, children: [{ type: 'text', text: label }] },
      ];
      if (s.title && s.domain) {
        children.push({ type: 'text', text: ' — ' });
        children.push({ type: 'em', children: [{ type: 'text', text: s.domain }] });
      }
      blocks.push({ type: 'paragraph', children });
    }
  }

  if (unusedSources.length > 0) {
    blocks.push({
      type: 'heading',
      depth: 3,
      children: [{ type: 'text', text: t('sectionOtherSources', undefined, '已查阅但未使用的来源') }],
    });
    unusedSources.forEach((s, idx) => {
      const label = s.title || s.domain || s.url;
      const children = [
        { type: 'text', text: `${idx + 1}. ` },
        { type: 'link', href: s.url, children: [{ type: 'text', text: label }] },
      ];
      if (s.title && s.domain) {
        children.push({ type: 'text', text: ' — ' });
        children.push({ type: 'em', children: [{ type: 'text', text: s.domain }] });
      }
      blocks.push({ type: 'paragraph', children });
    });
  }

  return blocks;
}

/**
 * =========================================================================
 * AST -> CLEAN MARKDOWN SERIALIZER (guarantees MD and DOCX match 100%!)
 * =========================================================================
 */
function serializeInlinesToMarkdown(inlines, insideTable = false) {
  let out = '';
  for (const n of inlines || []) {
    if (!n) continue;
    switch (n.type) {
      case 'text': {
        const txt = insideTable ? n.text.replace(/\|/g, '\\|').replace(/\n+/g, ' ') : n.text;
        out += txt;
        break;
      }
      case 'break':
        out += insideTable ? '<br>' : '  \n';
        break;
      case 'strong':
        out += `**${serializeInlinesToMarkdown(n.children, insideTable)}**`;
        break;
      case 'em':
        out += `*${serializeInlinesToMarkdown(n.children, insideTable)}*`;
        break;
      case 'underline':
        out += `<u>${serializeInlinesToMarkdown(n.children, insideTable)}</u>`;
        break;
      case 'del':
        out += `~~${serializeInlinesToMarkdown(n.children, insideTable)}~~`;
        break;
      case 'sup':
        out += `<sup>${serializeInlinesToMarkdown(n.children, insideTable)}</sup>`;
        break;
      case 'sub':
        out += `<sub>${serializeInlinesToMarkdown(n.children, insideTable)}</sub>`;
        break;
      case 'code':
        out += `\`${n.text}\``;
        break;
      case 'mathInline':
        out += `$${n.latex}$`;
        break;
      case 'bookmark':
        out += `<a id="${n.name}"></a>`;
        break;
      case 'citation':
        out += `<sup>[[${n.index}]](#${n.anchor})</sup>`;
        break;
      case 'link': {
        const txt = serializeInlinesToMarkdown(n.children, insideTable);
        out += `[${txt}](<${n.href}>)`;
        break;
      }
      case 'image': {
        const mdSrc = n.originalUrl || (n.src?.startsWith('data:') ? '' : n.src) || n.src;
        out += `![${(n.alt || '').replace(/[\[\]]/g, '')}](${mdSrc})`;
        break;
      }
      default:
        break;
    }
  }
  return out;
}

export function serializeAstToMarkdown(blocks, listIndent = '') {
  const parts = [];

  for (const blk of blocks || []) {
    if (!blk) continue;
    switch (blk.type) {
      case 'heading':
        parts.push(`${'#'.repeat(Math.min(6, Math.max(1, blk.depth || 1)))} ${serializeInlinesToMarkdown(blk.children)}`);
        break;
      case 'paragraph':
        parts.push(serializeInlinesToMarkdown(blk.children));
        break;
      case 'mathBlock':
        parts.push(`$$\n${blk.latex}\n$$`);
        break;
      case 'code':
        parts.push(`\`\`\`${blk.lang || ''}\n${blk.text || ''}\n\`\`\``);
        break;
      case 'hr':
        parts.push('---');
        break;
      case 'blockquote': {
        const inner = serializeAstToMarkdown(blk.blocks);
        parts.push(
          inner
            .split('\n')
            .map((l) => `> ${l}`)
            .join('\n')
        );
        break;
      }
      case 'list': {
        const lines = [];
        const start = Number.isFinite(blk.start) ? blk.start : 1;
        (blk.items || []).forEach((item, idx) => {
          const prefix = blk.ordered ? `${start + idx}. ` : '- ';
          const nextIndent = listIndent + '    ';
          const itemLines = [];
          (item.blocks || []).forEach((child, cIdx) => {
            if (child.type === 'list') {
              itemLines.push(serializeAstToMarkdown([child], nextIndent));
            } else {
              const md = serializeAstToMarkdown([child], nextIndent);
              if (cIdx === 0) {
                itemLines.push(listIndent + prefix + md.replace(/\n/g, `\n${nextIndent}`));
              } else {
                itemLines.push(nextIndent + md.replace(/\n/g, `\n${nextIndent}`));
              }
            }
          });
          lines.push(itemLines.join('\n'));
        });
        parts.push(lines.join('\n'));
        break;
      }
      case 'table': {
        const cellToMd = (cell) =>
          (cell.blocks || [])
            .map((b) => {
              if (b.type === 'paragraph' || b.type === 'heading') {
                return serializeInlinesToMarkdown(b.children, true);
              }
              return serializeAstToMarkdown([b]).replace(/\n+/g, '<br>');
            })
            .join('<br>')
            .trim();

        const headerRow = (blk.headers && blk.headers[0]) || [];
        const bodyRows = blk.rows || [];
        const lines = [];
        if (headerRow.length > 0) {
          lines.push(`| ${headerRow.map(cellToMd).join(' | ')} |`);
          lines.push(`| ${headerRow.map(() => '---').join(' | ')} |`);
        }
        bodyRows.forEach((row) => {
          lines.push(`| ${row.map(cellToMd).join(' | ')} |`);
        });
        parts.push(lines.join('\n'));
        break;
      }
      case 'image': {
        const mdSrc = blk.originalUrl || (blk.src?.startsWith('data:') ? '' : blk.src) || blk.src;
        parts.push(`![${(blk.alt || '').replace(/[\[\]]/g, '')}](${mdSrc})`);
        break;
      }
      case 'webPreview': {
        parts.push(`> [${blk.alt || '可视化图表'}（请在 Word 导出中查看高清渲染图）]`);
        break;
      }
      default:
        break;
    }
  }

  return parts.join('\n\n').replace(/\n{3,}/g, '\n\n').trim();
}

export function extractGeminiDomToMarkdown(container, options = {}) {
  const ast = extractGeminiDomToAst(container, options);
  return serializeAstToMarkdown(ast);
}

/**
 * Extract the ACTIVE Deep Research / Canvas report as BOTH AST blocks (for lossless DOCX) and Markdown (for .md).
 */
export function extractCanvasReport(settings = {}, contextNode = null) {
  const editorElement = findCanvasEditorElement(contextNode);
  if (!editorElement) return null;

  const title = readReportTitle(editorElement);
  const shouldExportSources = settings.includeReferences !== false;
  const shouldExportUnused = Boolean(settings.includeUnusedReferences);
  const sourceIndexMap = shouldExportSources ? collectCitationMap(editorElement) : new Map();
  const unusedSources = shouldExportSources && shouldExportUnused ? extractUnusedSources(editorElement) : [];

  const blocks = extractGeminiDomToAst(editorElement, { sourceIndexMap });

  try {
    const rawImgs = editorElement.querySelectorAll('img');
    const rawCanvases = editorElement.querySelectorAll('canvas');
    const rawSvgs = editorElement.querySelectorAll('svg');
    const rawIframes = editorElement.querySelectorAll('iframe');
    console.info('[DeepResearchtoWord] Canvas DOM media scan:', {
      editorTag: editorElement.tagName,
      editorId: editorElement.id,
      imgCount: rawImgs.length,
      imgSamples: Array.from(rawImgs).slice(0, 5).map((i) => ({
        src: (i.currentSrc || i.src || '').slice(0, 80),
        nat: `${i.naturalWidth}x${i.naturalHeight}`,
        inBtn: !!i.closest('button'),
        ariaHidden: i.getAttribute('aria-hidden'),
      })),
      canvasCount: rawCanvases.length,
      svgCount: rawSvgs.length,
      iframeCount: rawIframes.length,
    });
  } catch {
    // ignore
  }

  if (shouldExportSources) {
    blocks.push(...buildSourcesAstBlocks(sourceIndexMap, unusedSources));
  }

  if (settings.appendChatUrl) {
    const srcLabel = t('footerChatSource', undefined, '来源对话');
    blocks.push({
      type: 'paragraph',
      children: [
        { type: 'em', children: [{ type: 'text', text: `${srcLabel}: ` }, { type: 'link', href: window.location.href, children: [{ type: 'text', text: window.location.href }] }] },
      ],
    });
  }

  const markdown = serializeAstToMarkdown(blocks);
  return {
    title,
    blocks,
    markdown,
    sourceCount: sourceIndexMap.size,
  };
}
