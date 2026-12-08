/**
 * Pixel-Perfect Capturer for Gemini Deep Research `<web-preview> -> <iframe>` Interactive Charts
 * - Scrolls each `<web-preview>` into view FIRST and waits for Gemini's lazy-loaded cross-origin
 *   `<iframe>` to mount, render, and stabilize its full height (avoiding 66px unhydrated placeholders!)
 * - Targets the inner `<iframe>` directly so Gemini's thumbs-up/down feedback bar is excluded
 * - Measures true settled height AFTER hydration before choosing single-snap vs multi-strip stitching
 * - Detects blank/white loading frames and retries automatically
 * - Temporarily hides extension toasts and Gemini `.cdk-overlay-container` menus during capture
 * - Restores the user's exact scroll position when done
 */

function delay(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function waitFramesAndDelay(ms = 140) {
  return new Promise((resolve) => {
    requestAnimationFrame(() => {
      requestAnimationFrame(() => {
        setTimeout(resolve, ms);
      });
    });
  });
}

function findScrollParent(el) {
  let node = el?.parentElement;
  while (node && node !== document.body && node !== document.documentElement) {
    const style = window.getComputedStyle(node);
    const overflowY = style.overflowY;
    if ((overflowY === 'auto' || overflowY === 'scroll' || overflowY === 'overlay') && node.scrollHeight > node.clientHeight + 20) {
      return node;
    }
    node = node.parentElement;
  }
  return document.scrollingElement || document.documentElement;
}

function getClipBounds(scrollParent) {
  const vw = window.innerWidth;
  const vh = window.innerHeight;
  if (!scrollParent || scrollParent === document.documentElement || scrollParent === document.body) {
    return { left: 0, top: 64, right: vw, bottom: vh - 8 };
  }
  const r = scrollParent.getBoundingClientRect();
  return {
    left: Math.max(0, r.left),
    top: Math.max(0, r.top) + 2,
    right: Math.min(vw, r.right),
    bottom: Math.min(vh, r.bottom) - 2,
  };
}

function getScrollParentTop(scrollParent) {
  if (!scrollParent || scrollParent === document.documentElement || scrollParent === document.body) {
    return 0;
  }
  return scrollParent.getBoundingClientRect().top;
}

function setOverlaysHidden(hidden) {
  // Hide our toasts AND any open Gemini dropdown/tooltip overlays during the split-second screenshot snap
  document
    .querySelectorAll('.drw-toast-container, .drw-tooltip-panel, .cdk-overlay-container')
    .forEach((el) => {
      el.style.visibility = hidden ? 'hidden' : '';
    });
}

async function captureRegionViaBackground(rect, dpr) {
  setOverlaysHidden(true);
  await waitFramesAndDelay(80);
  try {
    const resp = await chrome.runtime.sendMessage({
      action: 'captureTabRegion',
      rect,
      dpr,
    });
    if (!resp?.success) {
      console.warn('[DeepResearchtoWord] captureTabRegion failed:', resp?.error || resp);
    }
    return resp;
  } finally {
    setOverlaysHidden(false);
  }
}

function dataUrlToBlob(dataUrl) {
  const commaIdx = String(dataUrl || '').indexOf(',');
  if (commaIdx < 0) throw new Error('Invalid data URL');
  const header = dataUrl.slice(0, commaIdx);
  const b64 = dataUrl.slice(commaIdx + 1);
  const mimeMatch = header.match(/data:([^;]+)/);
  const mime = mimeMatch ? mimeMatch[1] : 'image/png';
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new Blob([bytes], { type: mime });
}

async function dataUrlToBitmap(dataUrl) {
  // Pure in-memory decode (ZERO fetch() -> immune to Gemini's strict connect-src CSP!)
  const blob = dataUrlToBlob(dataUrl);
  return await createImageBitmap(blob);
}

/**
 * Detect whether a captured chart screenshot is an unrendered blank/solid-white frame.
 */
async function isMostlyBlankDataUrl(dataUrl) {
  let bmp = null;
  try {
    bmp = await dataUrlToBitmap(dataUrl);
    const sampleW = 32;
    const sampleH = 32;
    const canvas = document.createElement('canvas');
    canvas.width = sampleW;
    canvas.height = sampleH;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(bmp, 0, 0, sampleW, sampleH);
    const data = ctx.getImageData(0, 0, sampleW, sampleH).data;

    const r0 = data[0];
    const g0 = data[1];
    const b0 = data[2];
    let diffCount = 0;
    const totalPixels = sampleW * sampleH;

    for (let i = 0; i < data.length; i += 4) {
      const dr = Math.abs(data[i] - r0);
      const dg = Math.abs(data[i + 1] - g0);
      const db = Math.abs(data[i + 2] - b0);
      if (dr + dg + db > 18) {
        diffCount++;
      }
    }

    // Fewer than 0.6% distinct pixels -> almost certainly blank white/solid loading box
    return diffCount / totalPixels < 0.006;
  } catch {
    return false;
  } finally {
    if (bmp) bmp.close();
  }
}

function findInnerIframe(hostEl) {
  if (!hostEl) return null;
  if (hostEl.tagName === 'IFRAME') return hostEl;
  return hostEl.querySelector?.('iframe') || hostEl.shadowRoot?.querySelector?.('iframe') || null;
}

function getInnerChartTarget(hostEl) {
  if (!hostEl) return null;
  if (hostEl.tagName === 'IFRAME') return hostEl;
  const iframe = findInnerIframe(hostEl);
  if (iframe) {
    const r = iframe.getBoundingClientRect();
    if (r.width >= 80 && r.height >= 80) {
      return iframe;
    }
  }
  return hostEl;
}

/**
 * Scroll `<web-preview>` into view and wait until its lazy cross-origin `<iframe>`
 * has mounted, resized from the ~66px placeholder to its true full height, and stabilized!
 */
async function waitForChartReady(hostEl, scrollParent) {
  // Bring into center first to reliably trigger Angular/IntersectionObserver lazy hydration
  hostEl.scrollIntoView({ behavior: 'instant', block: 'center', inline: 'nearest' });
  await waitFramesAndDelay(220);

  const pollIntervalMs = 150;
  const maxWaitMs = 6000;
  const startedAt = Date.now();

  let lastHeight = -1;
  let stablePolls = 0;
  let nudged = false;

  while (Date.now() - startedAt < maxWaitMs) {
    const iframe = findInnerIframe(hostEl);
    const iframeRect = iframe ? iframe.getBoundingClientRect() : null;
    const hostRect = hostEl.getBoundingClientRect();

    // Prefer the inner iframe's height once mounted (excludes the ~66px thumbs-up/down footer)
    const activeHeight =
      iframeRect && iframeRect.height >= 40 ? Math.round(iframeRect.height) : Math.round(hostRect.height);
    const isExpanded = iframeRect ? iframeRect.height >= 100 : hostRect.height >= 120;

    if (isExpanded) {
      if (Math.abs(activeHeight - lastHeight) <= 2) {
        stablePolls++;
        // 3 consecutive stable polls (~450ms) once expanded -> height resize handshake finished!
        if (stablePolls >= 3) {
          // Extra settle time for web fonts / chart entrance animation paint
          await waitFramesAndDelay(380);
          return getInnerChartTarget(hostEl);
        }
      } else {
        stablePolls = 0;
      }
      lastHeight = activeHeight;
    } else {
      // Still unhydrated / collapsed (~0px or ~66px thumbs-up placeholder)
      stablePolls = 0;
      lastHeight = activeHeight;

      // At 1.5s, nudge scroll slightly to ensure IntersectionObserver fires
      if (!nudged && Date.now() - startedAt > 1400 && scrollParent) {
        nudged = true;
        scrollParent.scrollTop = Math.max(0, scrollParent.scrollTop + 40);
        await waitFramesAndDelay(120);
        hostEl.scrollIntoView({ behavior: 'instant', block: 'center', inline: 'nearest' });
      }

      // If an iframe exists with a legitimately compact height (80-99px) and has been stable > 2.5s
      if (iframeRect && iframeRect.height >= 80 && Date.now() - startedAt > 2500) {
        await waitFramesAndDelay(250);
        return iframe;
      }
    }

    await delay(pollIntervalMs);
  }

  return getInnerChartTarget(hostEl);
}

/**
 * Capture a single region with automatic blank-frame retry.
 */
async function captureRegionWithBlankRetry(getRectFn, dpr, maxRetries = 2) {
  let resp = null;
  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    const rect = getRectFn();
    if (!rect || rect.width < 40 || rect.height < 20) return null;
    resp = await captureRegionViaBackground(rect, dpr);
    if (!resp?.success || !resp.dataUrl) return resp;

    const blank = await isMostlyBlankDataUrl(resp.dataUrl);
    if (!blank || attempt === maxRetries) {
      return resp;
    }
    // Wait for inner iframe graphics/canvas to finish painting, then retry
    await delay(900);
  }
  return resp;
}

/**
 * Capture a single `<web-preview>` / `<iframe>` element as a full-height crisp PNG data URL.
 */
async function captureElementAsPng(hostEl, indexLabel = '') {
  if (!hostEl || !hostEl.isConnected) return null;

  const scrollParent = findScrollParent(hostEl);
  const dpr = window.devicePixelRatio || 1;

  // Step 1: Scroll into view & wait for lazy iframe hydration + height stabilization FIRST!
  const targetEl = await waitForChartReady(hostEl, scrollParent);
  if (!targetEl || !targetEl.isConnected) return null;

  const clip = getClipBounds(scrollParent);
  const clipHeight = Math.max(120, clip.bottom - clip.top);

  const settledRect = targetEl.getBoundingClientRect();
  const totalWidth = Math.round(settledRect.width);
  let totalHeight = Math.round(settledRect.height);

  // Reject unhydrated ~66px thumbs-up/down placeholder bars when no real iframe rendered
  if (totalWidth < 40 || totalHeight < 75) {
    console.warn(`[DeepResearchtoWord] Skipping unhydrated/tiny web-preview ${indexLabel}: ${totalWidth}x${totalHeight}`);
    return null;
  }

  // Step 2: Case 1 — Entire chart fits comfortably inside the visible scroll pane
  if (totalHeight <= clipHeight - 8) {
    // Scroll so the entire chart sits cleanly inside [clip.top, clip.bottom]
    const scrollParentTop = getScrollParentTop(scrollParent);
    const elTopInScroller = settledRect.top - scrollParentTop + scrollParent.scrollTop;
    const idealTopPadding = Math.min(24, Math.floor((clipHeight - totalHeight) / 2));
    scrollParent.scrollTop = Math.max(
      0,
      elTopInScroller - (clip.top - scrollParentTop) - idealTopPadding
    );
    await waitFramesAndDelay(200);

    const rect = targetEl.getBoundingClientRect();
    // Only take the single-snap fast path if 100% of the chart actually fits unclipped!
    if (rect.top >= clip.top - 2 && rect.bottom <= clip.bottom + 2 && rect.height <= clipHeight) {
      const resp = await captureRegionWithBlankRetry(() => {
        const r = targetEl.getBoundingClientRect();
        const left = Math.max(clip.left, r.left);
        const top = Math.max(clip.top, r.top);
        const right = Math.min(clip.right, r.right);
        const bottom = Math.min(clip.bottom, r.bottom);
        return { left, top, width: right - left, height: bottom - top };
      }, dpr);

      if (resp?.success && resp.dataUrl) {
        const finalW = resp.widthPx || Math.round(rect.width);
        const finalH = resp.heightPx || Math.round(rect.height);
        console.info(`[DeepResearchtoWord] Captured chart ${indexLabel}: ${finalW}x${finalH} (1 snap)`);
        return {
          src: resp.dataUrl,
          widthPx: finalW,
          heightPx: finalH,
        };
      }
      return null;
    }
    // Otherwise chart grew or couldn't fit in a single snap -> fall through to multi-strip stitching!
    totalHeight = Math.max(totalHeight, Math.round(rect.height));
  }

  // Step 3: Case 2 — Tall chart (> visible scroll pane height) -> multi-strip vertical scroll & stitch!
  const strips = [];
  let capturedBottomOffset = 0; // Exact CSS px from top of `targetEl` already captured

  for (let guard = 0; guard < 16 && capturedBottomOffset < totalHeight - 2; guard++) {
    const scrollParentTop = getScrollParentTop(scrollParent);
    const preRect = targetEl.getBoundingClientRect();
    totalHeight = Math.max(totalHeight, Math.round(preRect.height));

    // Dynamically compute element top in scroller on every strip (immune to upstream layout shifts)
    const elTopInScroller = preRect.top - scrollParentTop + scrollParent.scrollTop;
    const targetScrollTop = Math.max(
      0,
      elTopInScroller + capturedBottomOffset - (clip.top - scrollParentTop)
    );
    scrollParent.scrollTop = targetScrollTop;
    await waitFramesAndDelay(guard === 0 ? 240 : 180);

    const rect = targetEl.getBoundingClientRect();
    totalHeight = Math.max(totalHeight, Math.round(rect.height));

    const visLeft = Math.max(clip.left, rect.left);
    const visRight = Math.min(clip.right, rect.right);

    // Where in the viewport does the UNCAPTURED portion of `targetEl` start and end?
    const desiredViewportTop = Math.max(clip.top, rect.top + capturedBottomOffset);
    const desiredViewportBottom = Math.min(clip.bottom, rect.bottom);

    const stripHeight = desiredViewportBottom - desiredViewportTop;
    if (visRight - visLeft < 40 || stripHeight < 10) {
      break;
    }

    const captureFn = () => ({
      left: visLeft,
      top: desiredViewportTop,
      width: visRight - visLeft,
      height: stripHeight,
    });

    // Only apply blank-frame retry on the first strip (once painted, subsequent strips are already painted)
    const resp =
      guard === 0
        ? await captureRegionWithBlankRetry(captureFn, dpr, 2)
        : await captureRegionViaBackground(captureFn(), dpr);

    if (!resp?.success || !resp.dataUrl) break;

    strips.push({
      dataUrl: resp.dataUrl,
      widthCss: visRight - visLeft,
      heightCss: stripHeight,
    });

    const nextOffset = desiredViewportBottom - rect.top;
    if (nextOffset <= capturedBottomOffset + 4) {
      // Scroll container reached absolute bottom and cannot advance further
      break;
    }
    capturedBottomOffset = nextOffset;

    if (desiredViewportBottom >= rect.bottom - 2) break;
  }

  if (strips.length === 0) return null;
  if (strips.length === 1) {
    const finalW = Math.round(strips[0].widthCss);
    const finalH = Math.round(strips[0].heightCss);
    console.info(`[DeepResearchtoWord] Captured chart ${indexLabel}: ${finalW}x${finalH} (1 strip)`);
    return {
      src: strips[0].dataUrl,
      widthPx: finalW,
      heightPx: finalH,
    };
  }

  // Stitch strips seamlessly into one crisp PNG (CSP-proof in-memory Blob decode)
  let bitmaps = [];
  try {
    bitmaps = await Promise.all(strips.map((s) => dataUrlToBitmap(s.dataUrl)));
    const outPixelW = Math.max(...bitmaps.map((b) => b.width));
    const outPixelH = bitmaps.reduce((sum, b) => sum + b.height, 0);

    const canvas = document.createElement('canvas');
    canvas.width = outPixelW;
    canvas.height = outPixelH;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, outPixelW, outPixelH);

    let yCursor = 0;
    for (const bmp of bitmaps) {
      ctx.drawImage(bmp, 0, yCursor);
      yCursor += bmp.height;
    }

    const stitchedDataUrl = canvas.toDataURL('image/png');
    const finalW = Math.round(outPixelW / dpr);
    const finalH = Math.round(outPixelH / dpr);
    console.info(`[DeepResearchtoWord] Captured chart ${indexLabel}: ${finalW}x${finalH} (${strips.length} strips stitched)`);
    return {
      src: stitchedDataUrl,
      widthPx: finalW,
      heightPx: finalH,
    };
  } catch (stitchErr) {
    console.warn(`[DeepResearchtoWord] Strip stitch failed for chart ${indexLabel}, falling back to first strip:`, stitchErr);
    return {
      src: strips[0].dataUrl,
      widthPx: Math.round(strips[0].widthCss),
      heightPx: Math.round(strips[0].heightCss),
    };
  } finally {
    bitmaps.forEach((b) => b.close());
  }
}

function collectWebPreviewNodes(blocks, found = []) {
  for (const blk of blocks || []) {
    if (!blk) continue;
    if (blk.type === 'webPreview' && blk.element) {
      found.push(blk);
    } else if (blk.type === 'blockquote' && blk.blocks) {
      collectWebPreviewNodes(blk.blocks, found);
    } else if (blk.type === 'list' && blk.items) {
      blk.items.forEach((it) => collectWebPreviewNodes(it.blocks, found));
    } else if (blk.type === 'table') {
      [...(blk.headers || []), ...(blk.rows || [])].forEach((row) =>
        row.forEach((cell) => collectWebPreviewNodes(cell.blocks, found))
      );
    }
  }
  return found;
}

/**
 * Resolve all `{ type: 'webPreview', element }` AST nodes in-place into `{ type: 'image', src, widthPx, heightPx }`.
 */
export async function resolveWebPreviewsInAst(blocks, onProgress = null) {
  const previewNodes = collectWebPreviewNodes(blocks);
  if (previewNodes.length === 0) return 0;

  const primaryScroller = findScrollParent(previewNodes[0].element);
  const savedScrollTop = primaryScroller ? primaryScroller.scrollTop : 0;

  let capturedCount = 0;

  try {
    for (let i = 0; i < previewNodes.length; i++) {
      const node = previewNodes[i];
      const label = `${i + 1}/${previewNodes.length}`;
      if (onProgress) onProgress(i + 1, previewNodes.length);

      try {
        const result = await captureElementAsPng(node.element, label);
        if (result?.src) {
          node.type = 'image';
          node.src = result.src;
          node.widthPx = result.widthPx;
          node.heightPx = result.heightPx;
          delete node.element;
          capturedCount++;
        } else {
          node.type = 'paragraph';
          node.children = [{ type: 'em', children: [{ type: 'text', text: `[${node.alt || '可视化图表'}]` }] }];
          delete node.element;
        }
      } catch (err) {
        console.warn('[DeepResearchtoWord] Failed to capture web-preview chart:', err);
        node.type = 'paragraph';
        node.children = [{ type: 'em', children: [{ type: 'text', text: `[${node.alt || '可视化图表'}]` }] }];
        delete node.element;
      }
    }
  } finally {
    if (primaryScroller) {
      primaryScroller.scrollTop = savedScrollTop;
    }
  }

  return capturedCount;
}
