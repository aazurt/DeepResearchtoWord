/**
 * Unified Document AST -> Native Word (.docx) Compiler
 * Used directly by:
 *   1. Gemini Live DOM -> AST -> DOCX (zero lossy Markdown round-trip!)
 *   2. Manual Markdown -> AST -> DOCX (with CJK bold delimiter fix!)
 *
 * AST Schema:
 * Block nodes:
 *   - { type: 'heading', depth: 1..6, children: Inline[] }
 *   - { type: 'paragraph', align?: 'left'|'center'|'right', children: Inline[] }
 *   - { type: 'mathBlock', latex: string }
 *   - { type: 'code', lang: string, text: string }
 *   - { type: 'blockquote', blocks: Block[] }
 *   - { type: 'list', ordered: boolean, start?: number, items: ListItem[] }
 *       ListItem = { blocks: Block[] }
 *   - { type: 'table', headers: TableRow[], rows: TableRow[], aligns?: ('left'|'center'|'right')[] }
 *       TableRow = TableCell[]
 *       TableCell = { blocks: Block[], colSpan?: number, isHeader?: boolean, align?: 'left'|'center'|'right' }
 *   - { type: 'hr' }
 *   - { type: 'image', src: string, alt?: string }
 *
 * Inline nodes:
 *   - { type: 'text', text: string }
 *   - { type: 'break' }
 *   - { type: 'strong', children: Inline[] }
 *   - { type: 'em', children: Inline[] }
 *   - { type: 'underline', children: Inline[] }
 *   - { type: 'del', children: Inline[] }
 *   - { type: 'sup', children: Inline[] }
 *   - { type: 'sub', children: Inline[] }
 *   - { type: 'code', text: string }
 *   - { type: 'mathInline', latex: string }
 *   - { type: 'link', href: string, children: Inline[] }
 *   - { type: 'citation', index: number, anchor: string }
 *   - { type: 'bookmark', name: string }
 *   - { type: 'image', src: string, alt?: string }
 */

import JSZip from 'jszip';
import { latexToOmml } from '../shared/math.js';
import { stripEmojis } from '../shared/utils.js';
import {
  getPreset,
  buildStylesXml,
  buildNumberingXml,
  buildSettingsXml,
  buildFooterXml,
  buildContentTypesXml,
  buildRootRelsXml,
  buildCorePropsXml,
  buildAppPropsXml,
} from './styles.js';
import {
  PAGE_CONTENT_WIDTH_TWIPS,
  escapeXml,
  buildTextRun,
  buildBreakRun,
  buildParagraph,
  buildHorizontalRule,
  buildCodeBlock,
  buildBlockquote,
  computeColumnWidths,
  buildImageDrawing,
} from './xml.js';
import { fetchImageForDocx } from './imageFetcher.js';

class DocxRenderContext {
  constructor(preset, options) {
    this.preset = preset;
    this.options = options;
    this.hyperlinks = [];
    this.images = [];
    this.nextRelNum = 10;
    this.nextBookmarkId = 1;
    this.nextDocPrId = 1;
    this.orderedListCounter = 0;
  }

  cleanText(str) {
    const s = String(str ?? '');
    return this.options.stripEmoji ? stripEmojis(s) : s;
  }

  registerHyperlink(rawUrl) {
    const url = String(rawUrl || '').trim();
    if (!url || /^javascript:/i.test(url)) return null;
    const existing = this.hyperlinks.find((h) => h.url === url);
    if (existing) return existing.rId;
    const rId = `rId${this.nextRelNum++}`;
    this.hyperlinks.push({ rId, url });
    return rId;
  }

  registerImage(imgData) {
    if (!imgData || !imgData.bytes) return null;
    const rId = `rId${this.nextRelNum++}`;
    const ext = imgData.ext === 'jpeg' ? 'jpeg' : 'png';
    const index = this.images.length + 1;
    const filename = `image${index}.${ext}`;
    this.images.push({ rId, filename, bytes: imgData.bytes, ext });
    return {
      rId,
      relId: rId,
      docPrId: this.nextDocPrId++,
      name: filename,
      widthPx: imgData.widthPx,
      heightPx: imgData.heightPx,
    };
  }

  allocateOrderedNumId() {
    this.orderedListCounter += 1;
    return 1 + this.orderedListCounter;
  }

  allocateBookmarkId() {
    return this.nextBookmarkId++;
  }
}

async function renderInlines(inlines, runStyle, ctx) {
  if (!Array.isArray(inlines) || inlines.length === 0) return '';
  let xml = '';

  for (const node of inlines) {
    if (!node) continue;

    switch (node.type) {
      case 'text': {
        const txt = ctx.cleanText(node.text);
        if (txt) {
          xml += buildTextRun(txt, runStyle, ctx.preset);
        }
        break;
      }

      case 'break': {
        xml += buildBreakRun();
        break;
      }

      case 'strong': {
        xml += await renderInlines(node.children, { ...runStyle, bold: true }, ctx);
        break;
      }

      case 'em': {
        xml += await renderInlines(node.children, { ...runStyle, italic: true }, ctx);
        break;
      }

      case 'underline': {
        xml += await renderInlines(node.children, { ...runStyle, underline: true }, ctx);
        break;
      }

      case 'del': {
        xml += await renderInlines(node.children, { ...runStyle, strike: true }, ctx);
        break;
      }

      case 'sup': {
        xml += await renderInlines(
          node.children,
          { ...runStyle, superscript: true, size: Math.max(15, (runStyle.size || ctx.preset.bodySize) - 4) },
          ctx
        );
        break;
      }

      case 'sub': {
        xml += await renderInlines(
          node.children,
          { ...runStyle, subscript: true, size: Math.max(15, (runStyle.size || ctx.preset.bodySize) - 4) },
          ctx
        );
        break;
      }

      case 'code': {
        xml += buildTextRun(ctx.cleanText(node.text), { ...runStyle, code: true }, ctx.preset);
        break;
      }

      case 'mathInline': {
        const latex = String(node.latex || '').trim();
        if (latex) {
          const omml = latexToOmml(latex, false);
          xml += omml || buildTextRun(latex, { ...runStyle, code: true }, ctx.preset);
        }
        break;
      }

      case 'bookmark': {
        const bmId = ctx.allocateBookmarkId();
        const bmName = escapeXml(String(node.name || `bm_${bmId}`).replace(/[^a-zA-Z0-9_-]/g, '_'));
        xml += `<w:bookmarkStart w:id="${bmId}" w:name="${bmName}"/><w:bookmarkEnd w:id="${bmId}"/>`;
        break;
      }

      case 'citation': {
        const anchor = escapeXml(String(node.anchor || `ref-${node.index}`));
        const citeStyle = {
          ...runStyle,
          superscript: true,
          color: ctx.preset.linkColor,
          size: Math.max(15, (runStyle.size || ctx.preset.bodySize) - 4),
        };
        const label = `[${node.index}]`;
        xml += `<w:hyperlink w:anchor="${anchor}">${buildTextRun(label, citeStyle, ctx.preset)}</w:hyperlink>`;
        break;
      }

      case 'link': {
        const href = String(node.href || '').trim();
        const linkStyle = {
          ...runStyle,
          color: ctx.preset.linkColor,
          underline: !runStyle.superscript,
        };
        const inner = await renderInlines(node.children || [{ type: 'text', text: href }], linkStyle, ctx);
        if (href.startsWith('#')) {
          xml += `<w:hyperlink w:anchor="${escapeXml(href.slice(1))}">${inner}</w:hyperlink>`;
        } else {
          const rId = ctx.registerHyperlink(href);
          if (rId) {
            xml += `<w:hyperlink r:id="${rId}" w:history="1">${inner}</w:hyperlink>`;
          } else {
            xml += inner;
          }
        }
        break;
      }

      case 'image': {
        const imgData = await fetchImageForDocx(node.src, node.widthPx || 0, node.heightPx || 0);
        if (imgData) {
          const reg = ctx.registerImage(imgData);
          if (reg) {
            xml += buildImageDrawing(reg);
            break;
          }
        }
        const alt = node.alt ? `[图片: ${node.alt}]` : '[图片]';
        xml += buildTextRun(alt, { ...runStyle, italic: true, color: ctx.preset.mutedColor }, ctx.preset);
        break;
      }

      default:
        break;
    }
  }

  return xml;
}

function buildMathBlockParagraph(latex, ctx, extraPPr = '') {
  const clean = String(latex || '').trim();
  const ommlPara = latexToOmml(clean, true);
  if (ommlPara) {
    return buildParagraph(ommlPara, `<w:spacing w:before="140" w:after="160"/>${extraPPr}`);
  }
  return buildParagraph(
    buildTextRun(clean, { code: true }, ctx.preset),
    `<w:jc w:val="center"/><w:spacing w:before="140" w:after="160"/>${extraPPr}`
  );
}

function extractPlainTextFromInlines(inlines) {
  if (!Array.isArray(inlines)) return '';
  let out = '';
  for (const n of inlines) {
    if (!n) continue;
    if (n.type === 'text' || n.type === 'code') out += n.text || '';
    else if (n.type === 'mathInline') out += 'FORMULA';
    else if (n.type === 'citation') out += `[${n.index}]`;
    else if (n.type === 'break') out += ' ';
    else if (Array.isArray(n.children)) out += extractPlainTextFromInlines(n.children);
  }
  return out;
}

function extractPlainTextFromBlocks(blocks) {
  if (!Array.isArray(blocks)) return '';
  return blocks
    .map((b) => {
      if (!b) return '';
      if (b.children) return extractPlainTextFromInlines(b.children);
      if (b.type === 'list') return (b.items || []).map((it) => extractPlainTextFromBlocks(it.blocks)).join(' ');
      if (b.text) return b.text;
      return '';
    })
    .join(' ')
    .trim();
}

async function renderTableBlock(table, ctx) {
  const preset = ctx.preset;
  const headerRows = table.headers || [];
  const bodyRows = table.rows || [];
  const allRows = [...headerRows, ...bodyRows];
  if (allRows.length === 0) return '';

  // Compute total grid columns accounting for colSpan
  const rowColCount = (row) => row.reduce((sum, cell) => sum + Math.max(1, cell.colSpan || 1), 0);
  const totalCols = Math.max(1, ...allRows.map(rowColCount));

  // Build plain-text matrix for smart proportional column widths
  const expandPlainRow = (row) => {
    const out = new Array(totalCols).fill('');
    let col = 0;
    for (const cell of row) {
      const span = Math.max(1, cell.colSpan || 1);
      const txt = extractPlainTextFromBlocks(cell.blocks);
      const perCol = span > 1 ? txt.slice(0, Math.ceil(txt.length / span)) : txt;
      for (let s = 0; s < span && col < totalCols; s++) {
        out[col++] = perCol;
      }
    }
    return out;
  };

  const headerPlain = headerRows.length > 0 ? expandPlainRow(headerRows[0]) : new Array(totalCols).fill('');
  const bodyPlain = (headerRows.length > 0 ? bodyRows : bodyRows.slice(1)).map(expandPlainRow);
  const colWidths = computeColumnWidths(headerPlain, bodyPlain, PAGE_CONTENT_WIDTH_TWIPS);
  const gridXml = colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('');

  const renderCell = async (cell, colStart, isHeaderRow, isStriped) => {
    const span = Math.max(1, cell.colSpan || 1);
    let cellWidth = 0;
    for (let k = 0; k < span; k++) {
      cellWidth += colWidths[colStart + k] || 1200;
    }

    const isHeader = isHeaderRow || Boolean(cell.isHeader);
    const bgFill = isHeader ? preset.tableHeaderBg : isStriped ? preset.tableStripeBg : 'FFFFFF';
    const baseStyle = isHeader
      ? { bold: true, color: preset.tableHeaderColor, size: Math.max(18, preset.bodySize - 1) }
      : { color: preset.bodyColor, size: Math.max(18, preset.bodySize - 1) };

    const align = cell.align || (table.aligns && table.aligns[colStart]) || 'left';
    const jc = align === 'center' || align === 'right' ? align : 'left';

    const cellBlocks = cell.blocks && cell.blocks.length > 0 ? cell.blocks : [{ type: 'paragraph', children: [] }];
    let cellContentXml = '';

    const cellLine = preset.tableLineSpacing || 290;
    const cellRule = preset.lineRule || 'atLeast';

    for (let bi = 0; bi < cellBlocks.length; bi++) {
      const blk = cellBlocks[bi];
      const spacingAfter = bi === cellBlocks.length - 1 ? 0 : 60;
      if (blk.type === 'paragraph' || blk.type === 'heading') {
        const inner = await renderInlines(blk.children, baseStyle, ctx);
        cellContentXml += buildParagraph(
          inner || buildTextRun('', baseStyle, preset),
          `<w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="${spacingAfter}" w:line="${cellLine}" w:lineRule="${cellRule}"/><w:jc w:val="${jc}"/>`
        );
      } else if (blk.type === 'list') {
        cellContentXml += await renderListBlock(blk, ctx, 0, null, baseStyle, true);
      } else if (blk.type === 'mathBlock') {
        cellContentXml += buildMathBlockParagraph(blk.latex, ctx);
      } else if (blk.type === 'code') {
        cellContentXml += buildParagraph(
          buildTextRun(ctx.cleanText(blk.text), { ...baseStyle, code: true }, preset),
          `<w:spacing w:before="0" w:after="${spacingAfter}"/>`
        );
      }
    }

    if (!cellContentXml) {
      cellContentXml = buildParagraph(buildTextRun('', baseStyle, preset), '<w:spacing w:before="0" w:after="0"/>');
    }

    const gridSpanXml = span > 1 ? `<w:gridSpan w:val="${span}"/>` : '';

    return `<w:tc>
      <w:tcPr>
        <w:tcW w:w="${cellWidth}" w:type="dxa"/>
        ${gridSpanXml}
        <w:shd w:val="clear" w:color="auto" w:fill="${bgFill}"/>
        <w:tcMar>
          <w:top w:w="100" w:type="dxa"/>
          <w:bottom w:w="100" w:type="dxa"/>
          <w:left w:w="130" w:type="dxa"/>
          <w:right w:w="130" w:type="dxa"/>
        </w:tcMar>
        <w:vAlign w:val="center"/>
      </w:tcPr>
      ${cellContentXml}
    </w:tc>`;
  };

  let rowsXml = '';

  for (const hRow of headerRows) {
    let col = 0;
    const tcs = [];
    for (const cell of hRow) {
      tcs.push(await renderCell(cell, col, true, false));
      col += Math.max(1, cell.colSpan || 1);
    }
    rowsXml += `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${tcs.join('')}</w:tr>`;
  }

  for (let r = 0; r < bodyRows.length; r++) {
    const row = bodyRows[r];
    let col = 0;
    const tcs = [];
    for (const cell of row) {
      tcs.push(await renderCell(cell, col, false, r % 2 === 1));
      col += Math.max(1, cell.colSpan || 1);
    }
    rowsXml += `<w:tr><w:trPr><w:cantSplit/></w:trPr>${tcs.join('')}</w:tr>`;
  }

  const borderColor = preset.tableBorderColor;
  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="${PAGE_CONTENT_WIDTH_TWIPS}" w:type="dxa"/>
      <w:tblLayout w:type="fixed"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="${borderColor}"/>
        <w:left w:val="single" w:sz="4" w:space="0" w:color="${borderColor}"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="${borderColor}"/>
        <w:right w:val="single" w:sz="4" w:space="0" w:color="${borderColor}"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="${borderColor}"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="${borderColor}"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tblGrid>${gridXml}</w:tblGrid>
    ${rowsXml}
  </w:tbl>
  <w:p><w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr></w:p>`;
}

async function renderListBlock(list, ctx, level = 0, inheritedNumId = null, baseRunStyle = {}, compact = false) {
  let xml = '';
  const safeLevel = Math.min(5, level);
  const isOrdered = Boolean(list.ordered);
  const startNum = Number.isFinite(list.start) ? list.start : 1;
  const disableAuto = Boolean(ctx.options.plainTextNumbering);

  const numId = isOrdered
    ? disableAuto
      ? null
      : inheritedNumId || ctx.allocateOrderedNumId()
    : 1;

  const items = list.items || [];
  const afterSpacing = compact ? 40 : ctx.preset.listAfter || 80;
  const lineVal = compact ? ctx.preset.tableLineSpacing || 290 : ctx.preset.lineSpacing || 330;
  const lineRule = ctx.preset.lineRule || 'atLeast';
  const spacingXml = `<w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="${afterSpacing}" w:line="${lineVal}" w:lineRule="${lineRule}"/>`;

  for (let idx = 0; idx < items.length; idx++) {
    const item = items[idx];
    const blocks = item.blocks || [];
    let firstEmitted = false;

    for (const blk of blocks) {
      if (blk.type === 'list') {
        xml += await renderListBlock(blk, ctx, safeLevel + 1, null, baseRunStyle, compact);
        continue;
      }

      if (blk.type === 'mathBlock') {
        const indentTwips = 420 + safeLevel * 420;
        xml += buildMathBlockParagraph(blk.latex, ctx, `<w:ind w:left="${indentTwips}"/>`);
        firstEmitted = true;
        continue;
      }

      if (blk.type === 'paragraph' || blk.type === 'heading') {
        const style = blk.type === 'heading' ? { ...baseRunStyle, bold: true } : baseRunStyle;
        const inner = await renderInlines(blk.children, style, ctx);
        if (!firstEmitted) {
          firstEmitted = true;
          if (isOrdered && disableAuto) {
            const prefix = buildTextRun(`${startNum + idx}. `, baseRunStyle, ctx.preset);
            xml += buildParagraph(
              prefix + inner,
              `<w:pStyle w:val="ListParagraph"/>${spacingXml}<w:ind w:left="${safeLevel * 420}"/>`
            );
          } else {
            xml += buildParagraph(
              inner,
              `<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="${safeLevel}"/><w:numId w:val="${numId}"/></w:numPr>${spacingXml}`
            );
          }
        } else {
          const indentTwips = 420 + safeLevel * 420;
          xml += buildParagraph(inner, `${spacingXml}<w:ind w:left="${indentTwips}"/>`);
        }
        continue;
      }

      xml += await renderBlocks([blk], ctx);
    }
  }

  return xml;
}

async function renderBlocks(blocks, ctx, insideQuote = false) {
  let xml = '';

  for (const blk of blocks || []) {
    if (!blk) continue;

    switch (blk.type) {
      case 'heading': {
        const depth = Math.min(6, Math.max(1, blk.depth || 1));
        const inner = await renderInlines(blk.children, { isHeading: true }, ctx);
        if (inner) {
          xml += buildParagraph(inner, `<w:pStyle w:val="Heading${depth}"/>`);
        }
        break;
      }

      case 'paragraph': {
        const isSingleImage = blk.children?.length === 1 && blk.children[0].type === 'image';
        const runStyle = insideQuote ? { color: ctx.preset.mutedColor } : {};
        const inner = await renderInlines(blk.children, runStyle, ctx);
        if (!inner) break;

        let pPr = '<w:snapToGrid w:val="0"/>';
        if (isSingleImage) {
          pPr += '<w:spacing w:before="120" w:after="160"/><w:jc w:val="center"/>';
        } else {
          const lVal = ctx.preset.lineSpacing || 330;
          const lRule = ctx.preset.lineRule || 'atLeast';
          if (insideQuote) {
            pPr += `<w:spacing w:before="40" w:after="80" w:line="${lVal}" w:lineRule="${lRule}"/>`;
          } else {
            pPr += `<w:spacing w:before="0" w:after="${ctx.preset.paraAfter || 140}" w:line="${lVal}" w:lineRule="${lRule}"/>`;
          }
          if (blk.align === 'center' || blk.align === 'right') {
            pPr += `<w:jc w:val="${blk.align}"/>`;
          }
        }
        xml += buildParagraph(inner, pPr);
        break;
      }

      case 'mathBlock': {
        xml += buildMathBlockParagraph(blk.latex, ctx);
        break;
      }

      case 'code': {
        xml += buildCodeBlock(ctx.cleanText(blk.text), blk.lang || '', ctx.preset);
        break;
      }

      case 'blockquote': {
        const innerXml = await renderBlocks(blk.blocks, ctx, true);
        if (innerXml) {
          xml += buildBlockquote(innerXml, ctx.preset);
        }
        break;
      }

      case 'list': {
        xml += await renderListBlock(blk, ctx, 0, null);
        break;
      }

      case 'table': {
        xml += await renderTableBlock(blk, ctx);
        break;
      }

      case 'hr': {
        if (!ctx.options.stripHorizontalRules) {
          xml += buildHorizontalRule(ctx.preset);
        }
        break;
      }

      case 'image': {
        const inner = await renderInlines([blk], {}, ctx);
        if (inner) {
          xml += buildParagraph(inner, '<w:snapToGrid w:val="0"/><w:spacing w:before="120" w:after="160"/><w:jc w:val="center"/>');
        }
        break;
      }

      default:
        break;
    }
  }

  return xml;
}

function buildDocumentRelsXml(ctx, hasFooter) {
  let rels = `  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>\n`;

  if (hasFooter) {
    rels += `  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>\n`;
  }

  for (const link of ctx.hyperlinks) {
    rels += `  <Relationship Id="${link.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escapeXml(link.url)}" TargetMode="External"/>\n`;
  }

  for (const img of ctx.images) {
    rels += `  <Relationship Id="${img.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${img.filename}"/>\n`;
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${rels}</Relationships>`;
}

function buildDocumentXml(bodyXml, hasFooter) {
  const footerRef = hasFooter ? '<w:footerReference w:type="default" r:id="rId4"/>' : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
${bodyXml}
    <w:sectPr>
      ${footerRef}
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;
}

/**
 * Compile Document AST blocks directly into a native Word (.docx) package.
 */
export async function compileAstToDocx(blocks, options = {}) {
  const preset = getPreset(
    options.stylePreset || 'gemini',
    options.fontFamily || null,
    options.lineSpacingMode || 'normal'
  );
  const hasFooter = options.showPageNumbers !== false;
  const title = options.documentTitle || 'Gemini Deep Research';

  const ctx = new DocxRenderContext(preset, options);
  const bodyXml = await renderBlocks(blocks, ctx);

  const documentXml = buildDocumentXml(bodyXml, hasFooter);

  // Final safety check in browser: verify generated document.xml is strictly well-formed XML
  if (typeof DOMParser !== 'undefined') {
    const parsed = new DOMParser().parseFromString(documentXml, 'application/xml');
    const parseErr = parsed.querySelector('parsererror');
    if (parseErr) {
      console.error('[DeepResearchtoWord] Generated document.xml has XML syntax error:', parseErr.textContent);
      throw new Error(`生成的文档 XML 校验失败: ${parseErr.textContent?.slice(0, 120)}`);
    }
  }

  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    buildContentTypesXml(
      ctx.images.map((i) => i.ext),
      hasFooter
    )
  );
  zip.file('_rels/.rels', buildRootRelsXml());
  zip.file('docProps/core.xml', buildCorePropsXml(title));
  zip.file('docProps/app.xml', buildAppPropsXml());
  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', buildStylesXml(preset));
  zip.file('word/numbering.xml', buildNumberingXml(ctx.orderedListCounter, preset));
  zip.file('word/settings.xml', buildSettingsXml());
  if (hasFooter) {
    zip.file('word/footer1.xml', buildFooterXml(preset));
  }
  zip.file('word/_rels/document.xml.rels', buildDocumentRelsXml(ctx, hasFooter));

  for (const img of ctx.images) {
    zip.file(`word/media/${img.filename}`, img.bytes);
  }

  const uint8Array = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  const blob =
    typeof Blob !== 'undefined'
      ? new Blob([uint8Array], {
          type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        })
      : undefined;

  return {
    blob,
    uint8Array,
    stats: {
      hyperlinks: ctx.hyperlinks.length,
      images: ctx.images.length,
      orderedLists: ctx.orderedListCounter,
    },
  };
}
