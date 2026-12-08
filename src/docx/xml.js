/**
 * Low-level OOXML XML helpers for WordprocessingML.
 */

// Usable content width of A4 (11906 twips) minus 2 x 1440 twips (1 inch) margins = 9026 twips
export const PAGE_CONTENT_WIDTH_TWIPS = 9026;
// 1 inch = 914400 EMU; 9026 twips = ~6.268 inches = ~5731568 EMU
export const MAX_IMAGE_WIDTH_EMU = 5500000;
export const MAX_IMAGE_HEIGHT_EMU = 8200000;

export function escapeXml(str) {
  return String(str ?? '')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function buildTextRun(text, opts = {}, preset = null) {
  const safe = escapeXml(text);
  const rPrParts = [];

  if (opts.code && preset) {
    rPrParts.push(
      `<w:rFonts w:ascii="${preset.codeFont}" w:hAnsi="${preset.codeFont}" w:eastAsia="${preset.bodyFontEastAsia}" w:cs="${preset.codeFont}" w:hint="default"/>`
    );
    rPrParts.push(`<w:color w:val="${preset.inlineCodeColor}"/>`);
    rPrParts.push(`<w:sz w:val="${Math.max(18, preset.bodySize - 2)}"/>`);
    rPrParts.push(`<w:szCs w:val="${Math.max(18, preset.bodySize - 2)}"/>`);
    rPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${preset.inlineCodeBg}"/>`);
  } else if (opts.fontAscii || opts.fontEastAsia) {
    const asc = opts.fontAscii || preset?.bodyFontAscii || 'Microsoft YaHei';
    const ea = opts.fontEastAsia || preset?.bodyFontEastAsia || 'Microsoft YaHei';
    rPrParts.push(`<w:rFonts w:ascii="${asc}" w:hAnsi="${asc}" w:eastAsia="${ea}" w:cs="${asc}" w:hint="eastAsia"/>`);
  } else if (preset) {
    const asc = opts.isHeading ? preset.headingFontAscii : preset.bodyFontAscii;
    const ea = opts.isHeading ? preset.headingFontEastAsia : preset.bodyFontEastAsia;
    rPrParts.push(`<w:rFonts w:ascii="${asc}" w:hAnsi="${asc}" w:eastAsia="${ea}" w:cs="${asc}" w:hint="eastAsia"/>`);
  }
  if (opts.bold) rPrParts.push('<w:b/><w:bCs/>');
  if (opts.italic) rPrParts.push('<w:i/><w:iCs/>');
  if (opts.strike) rPrParts.push('<w:strike/>');
  if (opts.underline) rPrParts.push('<w:u w:val="single"/>');
  if (opts.color) rPrParts.push(`<w:color w:val="${opts.color}"/>`);
  if (opts.size) rPrParts.push(`<w:sz w:val="${opts.size}"/><w:szCs w:val="${opts.size}"/>`);
  if (opts.superscript) rPrParts.push('<w:vertAlign w:val="superscript"/>');
  if (opts.subscript) rPrParts.push('<w:vertAlign w:val="subscript"/>');

  const rPr = rPrParts.length ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';

  if (safe === '\n') {
    return `<w:r>${rPr}<w:br/></w:r>`;
  }

  // Handle embedded newlines inside a run cleanly
  if (safe.includes('\n')) {
    const segments = safe.split('\n');
    const inner = segments
      .map((seg, i) => `${i > 0 ? '<w:br/>' : ''}<w:t xml:space="preserve">${seg}</w:t>`)
      .join('');
    return `<w:r>${rPr}${inner}</w:r>`;
  }

  return `<w:r>${rPr}<w:t xml:space="preserve">${safe}</w:t></w:r>`;
}

export function buildBreakRun() {
  return '<w:r><w:br/></w:r>';
}

export function buildParagraph(innerXml, pPrXml = '') {
  const pPr = pPrXml ? `<w:pPr>${pPrXml}</w:pPr>` : '';
  return `<w:p>${pPr}${innerXml}</w:p>`;
}

export function buildHorizontalRule(preset) {
  return `<w:p>
    <w:pPr>
      <w:spacing w:before="120" w:after="160"/>
      <w:pBdr>
        <w:bottom w:val="single" w:sz="6" w:space="1" w:color="${preset.tableBorderColor}"/>
      </w:pBdr>
    </w:pPr>
  </w:p>`;
}

export function buildCodeBlock(codeText, lang, preset) {
  const lines = String(codeText || '').replace(/\r\n/g, '\n').split('\n');
  const rows = [];

  if (lang && lang.trim()) {
    rows.push(`<w:tr>
      <w:trPr><w:cantSplit/></w:trPr>
      <w:tc>
        <w:tcPr>
          <w:tcW w:w="${PAGE_CONTENT_WIDTH_TWIPS}" w:type="dxa"/>
          <w:shd w:val="clear" w:color="auto" w:fill="${preset.tableHeaderBg}"/>
          <w:tcMar>
            <w:top w:w="70" w:type="dxa"/>
            <w:bottom w:w="70" w:type="dxa"/>
            <w:left w:w="160" w:type="dxa"/>
            <w:right w:w="160" w:type="dxa"/>
          </w:tcMar>
        </w:tcPr>
        <w:p>
          <w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>
          ${buildTextRun(lang.trim().toUpperCase(), {
            bold: true,
            size: 16,
            color: preset.mutedColor,
            fontAscii: preset.codeFont,
            fontEastAsia: preset.bodyFontEastAsia,
          })}
        </w:p>
      </w:tc>
    </w:tr>`);
  }

  const codeParagraphs = lines
    .map((line) => {
      const displayLine = line.replace(/\t/g, '    ');
      return `<w:p>
        <w:pPr><w:spacing w:before="0" w:after="0" w:line="250" w:lineRule="auto"/></w:pPr>
        ${buildTextRun(displayLine || ' ', {
          size: 18,
          color: '24292F',
          fontAscii: preset.codeFont,
          fontEastAsia: preset.bodyFontEastAsia,
        })}
      </w:p>`;
    })
    .join('');

  rows.push(`<w:tr>
    <w:tc>
      <w:tcPr>
        <w:tcW w:w="${PAGE_CONTENT_WIDTH_TWIPS}" w:type="dxa"/>
        <w:shd w:val="clear" w:color="auto" w:fill="${preset.codeBg}"/>
        <w:tcMar>
          <w:top w:w="120" w:type="dxa"/>
          <w:bottom w:w="120" w:type="dxa"/>
          <w:left w:w="180" w:type="dxa"/>
          <w:right w:w="160" w:type="dxa"/>
        </w:tcMar>
      </w:tcPr>
      ${codeParagraphs}
    </w:tc>
  </w:tr>`);

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="${PAGE_CONTENT_WIDTH_TWIPS}" w:type="dxa"/>
      <w:tblLayout w:type="fixed"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="4" w:space="0" w:color="${preset.codeBorderColor}"/>
        <w:left w:val="single" w:sz="18" w:space="0" w:color="${preset.accentColor}"/>
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="${preset.codeBorderColor}"/>
        <w:right w:val="single" w:sz="4" w:space="0" w:color="${preset.codeBorderColor}"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="${preset.codeBorderColor}"/>
        <w:insideV w:val="none"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="${PAGE_CONTENT_WIDTH_TWIPS}"/></w:tblGrid>
    ${rows.join('')}
  </w:tbl>
  <w:p><w:pPr><w:spacing w:before="0" w:after="100"/></w:pPr></w:p>`;
}

export function buildBlockquote(innerParagraphsXml, preset) {
  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="${PAGE_CONTENT_WIDTH_TWIPS}" w:type="dxa"/>
      <w:tblLayout w:type="fixed"/>
      <w:tblBorders>
        <w:top w:val="none"/>
        <w:left w:val="single" w:sz="24" w:space="0" w:color="${preset.quoteBorderColor}"/>
        <w:bottom w:val="none"/>
        <w:right w:val="none"/>
        <w:insideH w:val="none"/>
        <w:insideV w:val="none"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="${PAGE_CONTENT_WIDTH_TWIPS}"/></w:tblGrid>
    <w:tr>
      <w:tc>
        <w:tcPr>
          <w:tcW w:w="${PAGE_CONTENT_WIDTH_TWIPS}" w:type="dxa"/>
          <w:shd w:val="clear" w:color="auto" w:fill="${preset.quoteBg}"/>
          <w:tcMar>
            <w:top w:w="100" w:type="dxa"/>
            <w:bottom w:w="100" w:type="dxa"/>
            <w:left w:w="200" w:type="dxa"/>
            <w:right w:w="160" w:type="dxa"/>
          </w:tcMar>
        </w:tcPr>
        ${innerParagraphsXml}
      </w:tc>
    </w:tr>
  </w:tbl>
  <w:p><w:pPr><w:spacing w:before="0" w:after="100"/></w:pPr></w:p>`;
}

/**
 * Compute proportional column widths in twips based on visual text weights.
 */
export function computeColumnWidths(headerTexts, bodyRowTexts, totalWidth = PAGE_CONTENT_WIDTH_TWIPS) {
  const colCount = Math.max(
    headerTexts.length,
    ...bodyRowTexts.map((r) => r.length),
    1
  );

  const weights = new Array(colCount).fill(8);
  const measure = (txt) => {
    const s = String(txt || '').trim();
    // CJK characters are visually wider than Latin
    let score = 0;
    for (const ch of s) {
      score += /[\u3000-\u9FFF\uF900-\uFAFF]/.test(ch) ? 1.8 : 1;
    }
    return Math.min(48, Math.max(6, score));
  };

  for (let c = 0; c < colCount; c++) {
    let colMax = measure(headerTexts[c]);
    let sum = colMax;
    let count = 1;
    for (const row of bodyRowTexts) {
      const m = measure(row[c]);
      colMax = Math.max(colMax, m);
      sum += m;
      count++;
    }
    const avg = sum / count;
    // Blend average and max so one outlier cell doesn't starve other columns
    weights[c] = Math.max(7, avg * 0.65 + colMax * 0.35);
  }

  const weightSum = weights.reduce((a, b) => a + b, 0);
  const minColWidth = Math.max(700, Math.floor(totalWidth / (colCount * 2.4)));
  const rawWidths = weights.map((w) => Math.max(minColWidth, Math.round((w / weightSum) * totalWidth)));
  const rawSum = rawWidths.reduce((a, b) => a + b, 0);

  // Normalize so total equals totalWidth exactly
  const scaled = rawWidths.map((w) => Math.floor((w / rawSum) * totalWidth));
  const diff = totalWidth - scaled.reduce((a, b) => a + b, 0);
  if (scaled.length > 0) scaled[scaled.length - 1] += diff;
  return scaled;
}

export function buildImageDrawing({ relId, rId, docPrId, name, widthPx, heightPx }) {
  const embedId = relId || rId;
  if (!embedId) {
    throw new Error('buildImageDrawing requires a valid relationship ID (relId/rId)');
  }
  // Convert px (96 DPI) to EMU (1 px = 9525 EMU) and fit within printable page bounds
  let wEmu = Math.round((widthPx || 480) * 9525);
  let hEmu = Math.round((heightPx || 320) * 9525);

  if (wEmu > MAX_IMAGE_WIDTH_EMU) {
    const ratio = MAX_IMAGE_WIDTH_EMU / wEmu;
    wEmu = MAX_IMAGE_WIDTH_EMU;
    hEmu = Math.round(hEmu * ratio);
  }
  if (hEmu > MAX_IMAGE_HEIGHT_EMU) {
    const ratio = MAX_IMAGE_HEIGHT_EMU / hEmu;
    hEmu = MAX_IMAGE_HEIGHT_EMU;
    wEmu = Math.round(wEmu * ratio);
  }

  const safeName = escapeXml(name || `image_${docPrId}`);

  return `<w:r>
    <w:drawing>
      <wp:inline distT="0" distB="0" distL="0" distR="0"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
        <wp:extent cx="${wEmu}" cy="${hEmu}"/>
        <wp:effectExtent l="0" t="0" r="0" b="0"/>
        <wp:docPr id="${docPrId}" name="${safeName}"/>
        <wp:cNvGraphicFramePr>
          <a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>
        </wp:cNvGraphicFramePr>
        <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:nvPicPr>
                <pic:cNvPr id="${docPrId}" name="${safeName}"/>
                <pic:cNvPicPr/>
              </pic:nvPicPr>
              <pic:blipFill>
                <a:blip r:embed="${embedId}"/>
                <a:stretch><a:fillRect/></a:stretch>
              </pic:blipFill>
              <pic:spPr>
                <a:xfrm>
                  <a:off x="0" y="0"/>
                  <a:ext cx="${wEmu}" cy="${hEmu}"/>
                </a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
  </w:r>`;
}
