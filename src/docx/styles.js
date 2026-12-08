/**
 * Word Style Presets, Unified Font Profiles & OOXML Boilerplate Parts
 * Guarantees 100% consistent typography in both Microsoft Word and WPS Office
 * by explicitly stamping w:rFonts across docDefaults, styles, lists, tables, links, and footers.
 */

export const FONT_PROFILES = {
  yahei: {
    bodyFontAscii: 'Microsoft YaHei',
    bodyFontEastAsia: 'Microsoft YaHei',
    headingFontAscii: 'Microsoft YaHei',
    headingFontEastAsia: 'Microsoft YaHei',
  },
  dengxian: {
    bodyFontAscii: 'DengXian',
    bodyFontEastAsia: 'DengXian',
    headingFontAscii: 'DengXian',
    headingFontEastAsia: 'DengXian',
  },
  songti: {
    bodyFontAscii: 'Times New Roman',
    bodyFontEastAsia: 'SimSun',
    headingFontAscii: 'Times New Roman',
    headingFontEastAsia: 'SimHei',
  },
  fangsong: {
    bodyFontAscii: 'Times New Roman',
    bodyFontEastAsia: 'FangSong',
    headingFontAscii: 'Times New Roman',
    headingFontEastAsia: 'SimHei',
  },
  kaiti: {
    bodyFontAscii: 'Times New Roman',
    bodyFontEastAsia: 'KaiTi',
    headingFontAscii: 'Times New Roman',
    headingFontEastAsia: 'SimHei',
  },
};

export const STYLE_PRESETS = {
  gemini: {
    id: 'gemini',
    bodyFontAscii: 'Microsoft YaHei',
    bodyFontEastAsia: 'Microsoft YaHei',
    headingFontAscii: 'Microsoft YaHei',
    headingFontEastAsia: 'Microsoft YaHei',
    codeFont: 'Consolas',
    bodySize: 21, // 10.5pt (五号)
    bodyColor: '1F1F1F',
    mutedColor: '5F6368',
    accentColor: '0B57D0',
    h1Color: '1F1F1F',
    h2Color: '1F1F1F',
    h3Color: '1F1F1F',
    h4Color: '303134',
    h1BorderColor: 'E0E3E7',
    tableHeaderBg: 'F0F4F9',
    tableHeaderColor: '1F1F1F',
    tableStripeBg: 'F8FAFD',
    tableBorderColor: 'DDE3EA',
    quoteBorderColor: '0B57D0',
    quoteBg: 'F8FAFD',
    codeBg: 'F0F4F9',
    codeBorderColor: 'DDE3EA',
    inlineCodeBg: 'EEF2F6',
    inlineCodeColor: '1F1F1F',
    linkColor: '0B57D0',
    lineSpacing: 336, // ~1.4x airy Gemini reading rhythm
  },
  academic: {
    id: 'academic',
    bodyFontAscii: 'Times New Roman',
    bodyFontEastAsia: 'SimSun',
    headingFontAscii: 'Times New Roman',
    headingFontEastAsia: 'SimHei',
    codeFont: 'Consolas',
    bodySize: 21, // 10.5pt
    bodyColor: '000000',
    mutedColor: '4A4A4A',
    accentColor: '1F4E79',
    h1Color: '000000',
    h2Color: '000000',
    h3Color: '1A1A1A',
    h4Color: '222222',
    h1BorderColor: '333333',
    tableHeaderBg: 'F2F2F2',
    tableHeaderColor: '000000',
    tableStripeBg: 'FAFAFA',
    tableBorderColor: '8C8C8C',
    quoteBorderColor: '595959',
    quoteBg: 'F7F7F7',
    codeBg: 'F5F5F5',
    codeBorderColor: 'CCCCCC',
    inlineCodeBg: 'F0F0F0',
    inlineCodeColor: '333333',
    linkColor: '0563C1',
    lineSpacing: 340,
  },
  business: {
    id: 'business',
    bodyFontAscii: 'Microsoft YaHei',
    bodyFontEastAsia: 'Microsoft YaHei',
    headingFontAscii: 'Microsoft YaHei',
    headingFontEastAsia: 'Microsoft YaHei',
    codeFont: 'Consolas',
    bodySize: 21,
    bodyColor: '222831',
    mutedColor: '64748B',
    accentColor: '0F4C81',
    h1Color: '0F4C81',
    h2Color: '1E3A5F',
    h3Color: '2C5282',
    h4Color: '334155',
    h1BorderColor: 'CBD5E1',
    tableHeaderBg: '0F4C81',
    tableHeaderColor: 'FFFFFF',
    tableStripeBg: 'F1F5F9',
    tableBorderColor: 'CBD5E1',
    quoteBorderColor: '0F4C81',
    quoteBg: 'F8FAFC',
    codeBg: 'F1F5F9',
    codeBorderColor: 'CBD5E1',
    inlineCodeBg: 'E2E8F0',
    inlineCodeColor: '0F4C81',
    linkColor: '0369A1',
    lineSpacing: 312,
  },
};

export const LINE_SPACING_PROFILES = {
  // Using w:lineRule="atLeast" (in twips, 20 twips = 1pt) + snapToGrid=0
  // avoids Microsoft YaHei's 1.32x auto-line-height bloat while never clipping inline math!
  compact: { lineSpacing: 290, tableLineSpacing: 260, lineRule: 'atLeast', paraAfter: 100, listAfter: 60 },
  normal: { lineSpacing: 330, tableLineSpacing: 290, lineRule: 'atLeast', paraAfter: 140, listAfter: 80 },
  relaxed: { lineSpacing: 380, tableLineSpacing: 320, lineRule: 'atLeast', paraAfter: 180, listAfter: 100 },
};

export function getPreset(name, fontFamily = null, lineSpacingMode = 'normal') {
  const base = STYLE_PRESETS[name] || STYLE_PRESETS.gemini;
  const fontOverride =
    fontFamily && fontFamily !== 'auto' && FONT_PROFILES[fontFamily] ? FONT_PROFILES[fontFamily] : {};
  const spacing = LINE_SPACING_PROFILES[lineSpacingMode] || LINE_SPACING_PROFILES.normal;
  return { ...base, ...fontOverride, ...spacing };
}

export function buildRFontsXml(ascii, eastAsia, hint = 'eastAsia') {
  return `<w:rFonts w:ascii="${ascii}" w:hAnsi="${ascii}" w:eastAsia="${eastAsia}" w:cs="${ascii}" w:hint="${hint}"/>`;
}

export function buildStylesXml(preset) {
  const {
    bodyFontAscii,
    bodyFontEastAsia,
    headingFontAscii,
    headingFontEastAsia,
    codeFont,
    bodySize,
    bodyColor,
    h1Color,
    h2Color,
    h3Color,
    h4Color,
    h1BorderColor,
    linkColor,
    lineSpacing,
    lineRule = 'atLeast',
    paraAfter = 140,
    listAfter = 80,
  } = preset;

  const rFontsBody = buildRFontsXml(bodyFontAscii, bodyFontEastAsia);
  const rFontsHeading = buildRFontsXml(headingFontAscii, headingFontEastAsia);

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        ${rFontsBody}
        <w:color w:val="${bodyColor}"/>
        <w:sz w:val="${bodySize}"/>
        <w:szCs w:val="${bodySize}"/>
        <w:lang w:val="en-US" w:eastAsia="zh-CN"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:snapToGrid w:val="0"/>
        <w:spacing w:before="0" w:after="${paraAfter}" w:line="${lineSpacing}" w:lineRule="${lineRule}"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>

  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:snapToGrid w:val="0"/>
      <w:spacing w:before="0" w:after="${paraAfter}" w:line="${lineSpacing}" w:lineRule="${lineRule}"/>
    </w:pPr>
    <w:rPr>
      ${rFontsBody}
      <w:color w:val="${bodyColor}"/>
      <w:sz w:val="${bodySize}"/>
      <w:szCs w:val="${bodySize}"/>
    </w:rPr>
  </w:style>

  <w:style w:type="table" w:default="1" w:styleId="TableNormal">
    <w:name w:val="Normal Table"/>
    <w:rPr>
      ${rFontsBody}
      <w:color w:val="${bodyColor}"/>
      <w:sz w:val="${Math.max(18, bodySize - 1)}"/>
      <w:szCs w:val="${Math.max(18, bodySize - 1)}"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:keepLines/>
      <w:spacing w:before="260" w:after="180" w:line="280" w:lineRule="auto"/>
      <w:pBdr>
        <w:bottom w:val="single" w:sz="6" w:space="6" w:color="${h1BorderColor}"/>
      </w:pBdr>
      <w:outlineLvl w:val="0"/>
    </w:pPr>
    <w:rPr>
      ${rFontsHeading}
      <w:b/>
      <w:bCs/>
      <w:color w:val="${h1Color}"/>
      <w:sz w:val="36"/>
      <w:szCs w:val="36"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:keepLines/>
      <w:spacing w:before="280" w:after="140" w:line="276" w:lineRule="auto"/>
      <w:outlineLvl w:val="1"/>
    </w:pPr>
    <w:rPr>
      ${rFontsHeading}
      <w:b/>
      <w:bCs/>
      <w:color w:val="${h2Color}"/>
      <w:sz w:val="28"/>
      <w:szCs w:val="28"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:keepLines/>
      <w:spacing w:before="220" w:after="110" w:line="276" w:lineRule="auto"/>
      <w:outlineLvl w:val="2"/>
    </w:pPr>
    <w:rPr>
      ${rFontsHeading}
      <w:b/>
      <w:bCs/>
      <w:color w:val="${h3Color}"/>
      <w:sz w:val="24"/>
      <w:szCs w:val="24"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading4">
    <w:name w:val="heading 4"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:keepLines/>
      <w:spacing w:before="180" w:after="90" w:line="276" w:lineRule="auto"/>
      <w:outlineLvl w:val="3"/>
    </w:pPr>
    <w:rPr>
      ${rFontsHeading}
      <w:b/>
      <w:bCs/>
      <w:color w:val="${h4Color}"/>
      <w:sz w:val="22"/>
      <w:szCs w:val="22"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading5">
    <w:name w:val="heading 5"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:keepLines/>
      <w:spacing w:before="150" w:after="80"/>
      <w:outlineLvl w:val="4"/>
    </w:pPr>
    <w:rPr>
      ${rFontsHeading}
      <w:b/>
      <w:bCs/>
      <w:color w:val="${h4Color}"/>
      <w:sz w:val="21"/>
      <w:szCs w:val="21"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading6">
    <w:name w:val="heading 6"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:keepLines/>
      <w:spacing w:before="140" w:after="80"/>
      <w:outlineLvl w:val="5"/>
    </w:pPr>
    <w:rPr>
      ${rFontsHeading}
      <w:b/>
      <w:i/>
      <w:color w:val="${h4Color}"/>
      <w:sz w:val="21"/>
      <w:szCs w:val="21"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="ListParagraph">
    <w:name w:val="List Paragraph"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr>
      <w:snapToGrid w:val="0"/>
      <w:spacing w:before="0" w:after="${listAfter}" w:line="${lineSpacing}" w:lineRule="${lineRule}"/>
    </w:pPr>
    <w:rPr>
      ${rFontsBody}
      <w:color w:val="${bodyColor}"/>
      <w:sz w:val="${bodySize}"/>
      <w:szCs w:val="${bodySize}"/>
    </w:rPr>
  </w:style>

  <w:style w:type="character" w:styleId="Hyperlink">
    <w:name w:val="Hyperlink"/>
    <w:rPr>
      ${rFontsBody}
      <w:color w:val="${linkColor}"/>
      <w:u w:val="single"/>
    </w:rPr>
  </w:style>

  <w:style w:type="character" w:styleId="CodeChar">
    <w:name w:val="Code Char"/>
    <w:rPr>
      ${buildRFontsXml(codeFont, bodyFontEastAsia, 'default')}
      <w:sz w:val="19"/>
      <w:szCs w:val="19"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Footer">
    <w:name w:val="footer"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr>
      <w:jc w:val="center"/>
      <w:spacing w:before="0" w:after="0"/>
    </w:pPr>
    <w:rPr>
      ${rFontsBody}
      <w:color w:val="7F8C8D"/>
      <w:sz w:val="18"/>
      <w:szCs w:val="18"/>
    </w:rPr>
  </w:style>
</w:styles>`;
}

export function buildNumberingXml(orderedListCount = 1, preset = STYLE_PRESETS.gemini) {
  const rFontsBody = buildRFontsXml(preset.bodyFontAscii, preset.bodyFontEastAsia);
  const bulletGlyphs = ['\u2022', '\u25E6', '\u25AA', '\u2022', '\u25E6', '\u25AA'];
  const bulletLevels = bulletGlyphs
    .map((glyph, lvl) => {
      const left = 420 + lvl * 420;
      const hanging = 240;
      return `    <w:lvl w:ilvl="${lvl}">
      <w:start w:val="1"/>
      <w:numFmt w:val="bullet"/>
      <w:lvlText w:val="${glyph}"/>
      <w:lvlJc w:val="left"/>
      <w:pPr>
        <w:ind w:left="${left}" w:hanging="${hanging}"/>
      </w:pPr>
      <w:rPr>
        ${rFontsBody}
        <w:color w:val="${preset.bodyColor}"/>
      </w:rPr>
    </w:lvl>`;
    })
    .join('\n');

  const decimalFmts = ['decimal', 'lowerLetter', 'lowerRoman', 'decimal', 'lowerLetter', 'lowerRoman'];
  const decimalLevels = decimalFmts
    .map((fmt, lvl) => {
      const left = 420 + lvl * 420;
      const hanging = 280;
      return `    <w:lvl w:ilvl="${lvl}">
      <w:start w:val="1"/>
      <w:numFmt w:val="${fmt}"/>
      <w:lvlText w:val="%${lvl + 1}."/>
      <w:lvlJc w:val="left"/>
      <w:pPr>
        <w:ind w:left="${left}" w:hanging="${hanging}"/>
      </w:pPr>
      <w:rPr>
        ${rFontsBody}
        <w:color w:val="${preset.bodyColor}"/>
      </w:rPr>
    </w:lvl>`;
    })
    .join('\n');

  let numInstances = `  <w:num w:numId="1">
    <w:abstractNumId w:val="0"/>
  </w:num>\n`;

  const totalOrdered = Math.max(1, orderedListCount);
  for (let i = 0; i < totalOrdered; i++) {
    const numId = 2 + i;
    numInstances += `  <w:num w:numId="${numId}">
    <w:abstractNumId w:val="1"/>
    <w:lvlOverride w:ilvl="0">
      <w:startOverride w:val="1"/>
    </w:lvlOverride>
  </w:num>\n`;
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:multiLevelType w:val="hybridMultilevel"/>
${bulletLevels}
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:multiLevelType w:val="hybridMultilevel"/>
${decimalLevels}
  </w:abstractNum>
${numInstances}</w:numbering>`;
}

export function buildSettingsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:zoom w:percent="100"/>
  <w:defaultTabStop w:val="420"/>
  <w:characterSpacingControl w:val="compressPunctuation"/>
  <w:compat>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  </w:compat>
  <m:mathPr>
    <m:mathFont m:val="Cambria Math"/>
    <m:brkBin m:val="before"/>
    <m:brkBinSub m:val="--"/>
    <m:smallFrac m:val="0"/>
    <m:dispDef/>
    <m:lMargin m:val="0"/>
    <m:rMargin m:val="0"/>
    <m:defJc m:val="centerGroup"/>
    <m:wrapIndent m:val="1440"/>
    <m:intLim m:val="subSup"/>
    <m:naryLim m:val="undOvr"/>
  </m:mathPr>
</w:settings>`;
}

export function buildFooterXml(preset = STYLE_PRESETS.gemini) {
  const rFontsBody = buildRFontsXml(preset.bodyFontAscii, preset.bodyFontEastAsia);
  const fPr = `<w:rPr>${rFontsBody}<w:color w:val="7F8C8D"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr>
      <w:pStyle w:val="Footer"/>
      <w:jc w:val="center"/>
    </w:pPr>
    <w:r>${fPr}<w:t xml:space="preserve">- </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r>${fPr}<w:t>1</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r>${fPr}<w:t xml:space="preserve"> / </w:t></w:r>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r>${fPr}<w:t>1</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
    <w:r>${fPr}<w:t xml:space="preserve"> -</w:t></w:r>
  </w:p>
</w:ftr>`;
}

export function buildContentTypesXml(imageExtensions = [], hasFooter = true) {
  const extMap = {
    png: 'image/png',
    jpeg: 'image/jpeg',
    jpg: 'image/jpeg',
    gif: 'image/gif',
    webp: 'image/webp',
  };
  const uniqueExts = Array.from(new Set(imageExtensions.map((e) => e.toLowerCase())));
  const imageDefaults = uniqueExts
    .filter((e) => extMap[e])
    .map((e) => `  <Default Extension="${e}" ContentType="${extMap[e]}"/>`)
    .join('\n');

  const footerOverride = hasFooter
    ? `  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>\n`
    : '';

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
${imageDefaults ? imageDefaults + '\n' : ''}  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
${footerOverride}  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`;
}

export function buildRootRelsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`;
}

export function buildCorePropsXml(title = 'Gemini Deep Research') {
  const now = new Date().toISOString();
  const safeTitle = String(title || 'Gemini Deep Research')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:dcterms="http://purl.org/dc/terms/"
                   xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${safeTitle}</dc:title>
  <dc:creator>DeepResearchtoWord</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>
</cp:coreProperties>`;
}

export function buildAppPropsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>DeepResearchtoWord</Application>
</Properties>`;
}
