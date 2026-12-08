/**
 * Local LaTeX -> MathML -> Word OMML converter using KaTeX + mathml2omml.
 * Includes strict OOXML sanitization so Microsoft Word & WPS open every equation cleanly.
 */

import katex from 'katex';
import { mml2omml } from 'mathml2omml';

/**
 * Render LaTeX to clean MathML (suitable for pasting into Word or converting to OMML).
 */
export function latexToMathML(latex, displayMode = false) {
  const cleanLatex = String(latex || '').trim();
  if (!cleanLatex) return '';

  const html = katex.renderToString(cleanLatex, {
    output: 'mathml',
    throwOnError: false,
    strict: 'ignore',
    displayMode: Boolean(displayMode),
  });

  const match = html.match(/<math[\s\S]*?<\/math>/);
  if (!match) return '';

  let mathml = match[0];
  // Remove <annotation> blocks (not supported by mathml2omml and unnecessary for Word)
  mathml = mathml.replace(/<annotation\b[^>]*>[\s\S]*?<\/annotation>/gi, '');
  // Unwrap <semantics> if only one child remains
  mathml = mathml.replace(/<semantics>([\s\S]*?)<\/semantics>/gi, '$1');
  // Remove invisible math operators that can create stray boxes in older Word versions
  mathml = mathml.replace(/<mo>[\u2061\u2062\u2063\u2064]<\/mo>/g, '');

  return mathml;
}

/**
 * Sanitize OMML produced by mathml2omml to strictly conform to Word's OOXML math schema.
 */
export function sanitizeOmml(rawOmml) {
  if (!rawOmml || !rawOmml.includes('<m:oMath')) return null;

  let omml = rawOmml;

  // 1. Strip redundant xmlns declarations on <m:oMath> (already declared on <w:document>)
  omml = omml.replace(
    /<m:oMath\s+[^>]*>/g,
    '<m:oMath>'
  );

  // 2. Remove invalid m:sty values like m:val="undefined" or empty values
  omml = omml.replace(/<m:sty\s+m:val="(?:undefined|null|)"\s*\/>/g, '');
  omml = omml.replace(/\s+m:val="undefined"/g, '');

  // 3. Fix <m:r> child ordering: <m:rPr> MUST precede <w:rPr> in OOXML CT_R
  omml = omml.replace(
    /<m:r>(<w:rPr(?:\s*\/>|>[\s\S]*?<\/w:rPr>))(<m:rPr>[\s\S]*?<\/m:rPr>)/g,
    '<m:r>$2$1'
  );

  // 4. Remove empty <w:rPr/> inside <m:r> (unnecessary and keeps XML clean)
  omml = omml.replace(/<w:rPr\s*\/>/g, '');

  // 5. Remove empty <m:rPr/> or <m:rPr></m:rPr>
  omml = omml.replace(/<m:rPr\s*\/>|<m:rPr><\/m:rPr>/g, '');

  // 6. Strip control characters illegal in XML 1.0
  omml = omml.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '');

  // 7. CRITICAL FIX: mathml2omml does NOT XML-escape `<`, `>`, `&` inside <m:t> text nodes
  // (e.g., `a < b` produced `<m:t xml:space="preserve"><</m:t>`, corrupting word/document.xml!).
  omml = omml.replace(/(<m:t\b[^>]*>)([\s\S]*?)(<\/m:t>)/g, (_, open, content, close) => {
    const escaped = content
      .replace(/&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
    return `${open}${escaped}${close}`;
  });

  // 8. Basic tag balance verification: must start with <m:oMath> and end with </m:oMath>
  if (!omml.startsWith('<m:oMath>') || !omml.endsWith('</m:oMath>')) {
    return null;
  }

  // 9. Strict XML parse check in browser context so malformed OMML can NEVER corrupt a .docx
  if (typeof DOMParser !== 'undefined') {
    try {
      const wrapped = `<root xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${omml}</root>`;
      const doc = new DOMParser().parseFromString(wrapped, 'application/xml');
      if (doc.querySelector('parsererror')) {
        console.warn('[DeepResearchtoWord] Rejected malformed OMML after sanitization');
        return null;
      }
    } catch {
      return null;
    }
  }

  return omml;
}

/**
 * Convert LaTeX string to native Word OMML (<m:oMath> for inline, or <m:oMathPara> for display).
 * Returns null if conversion fails so caller can fall back gracefully to plain text.
 */
export function latexToOmml(latex, displayMode = false) {
  try {
    const mathml = latexToMathML(latex, displayMode);
    if (!mathml) return null;

    const rawOmml = mml2omml(mathml);
    const omml = sanitizeOmml(rawOmml);
    if (!omml) return null;

    if (displayMode) {
      return `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>${omml}</m:oMathPara>`;
    }
    return omml;
  } catch (err) {
    console.warn('[DeepResearchtoWord] OMML conversion failed, falling back to text:', latex, err);
    return null;
  }
}
