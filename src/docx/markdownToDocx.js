/**
 * Markdown -> Unified Document AST -> Native Word (.docx)
 * Includes CJK flanking bold/italic fix so `**中文：**正文` and `**“引号”**` render cleanly as bold!
 */

import { marked } from 'marked';
import { compileAstToDocx } from './astToDocx.js';

function decodeHtmlEntities(str) {
  return String(str || '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&nbsp;/g, ' ');
}

function preprocessMarkdown(markdown) {
  const mathBlocks = [];
  const mathInlines = [];
  const codeProtections = [];

  let text = String(markdown || '').replace(/\r\n/g, '\n');

  // 1. Protect fenced code blocks
  text = text.replace(/(^|\n)(```[\s\S]*?\n```|~~~[\s\S]*?\n~~~)(?=\n|$)/g, (_, pre, block) => {
    const id = codeProtections.length;
    codeProtections.push(block);
    return `${pre}@@DPRCODEBLOCK_${id}@@`;
  });

  // 2. Protect inline code spans
  text = text.replace(/`[^`\n]+`/g, (match) => {
    const id = codeProtections.length;
    codeProtections.push(match);
    return `@@DPRCODEINLINE_${id}@@`;
  });

  // 3. Extract display math blocks
  text = text.replace(/\$\$([\s\S]+?)\$\$/g, (_, latex) => {
    const id = mathBlocks.length;
    mathBlocks.push(latex.trim());
    return `\n\n@@DPRMATHBLOCK_${id}@@\n\n`;
  });
  text = text.replace(/\\\[([\s\S]+?)\\\]/g, (_, latex) => {
    const id = mathBlocks.length;
    mathBlocks.push(latex.trim());
    return `\n\n@@DPRMATHBLOCK_${id}@@\n\n`;
  });

  // 4. Extract inline math
  text = text.replace(/\\\((.+?)\\\)/g, (_, latex) => {
    const id = mathInlines.length;
    mathInlines.push(latex.trim());
    return `@@DPRMATHINLINE_${id}@@`;
  });
  text = text.replace(/(?<!\\)\$(?!\s)([^$\n]+?)(?<!\s)\$/g, (match, inner) => {
    const trimmed = inner.trim();
    if (/^\d[\d,.]*\s+/.test(trimmed) && !/[\\^_{}=<>+\-*/|]/.test(trimmed)) {
      return match;
    }
    const id = mathInlines.length;
    mathInlines.push(trimmed);
    return `@@DPRMATHINLINE_${id}@@`;
  });

  // 5. Fix CommonMark CJK flanking delimiter issue for **bold** (e.g., **核心结论（2026）：**市场规模)
  // Convert unambiguous **...** spans adjacent to CJK/punctuation into <strong>...</strong>
  // so marked preserves them instead of emitting literal asterisks.
  text = text.replace(/\*\*([^\s*\n](?:[^\n]*?[^\s*\n])?)\*\*/g, (match, inner) => {
    // Only rewrite if inner contains punctuation or CJK characters that trigger CommonMark flanking failures
    if (/[：；，。、（）【】《》“”‘’！？—·\u4e00-\u9fff]/.test(inner)) {
      return `<strong>${inner}</strong>`;
    }
    return match;
  });

  // 6. Restore protected code blocks & inline code
  text = text.replace(/@@DPRCODEINLINE_(\d+)@@/g, (_, idx) => codeProtections[Number(idx)]);
  text = text.replace(/@@DPRCODEBLOCK_(\d+)@@/g, (_, idx) => codeProtections[Number(idx)]);

  return { text, mathBlocks, mathInlines };
}

function expandPlaceholdersToInlines(str, mathBlocks, mathInlines) {
  const out = [];
  if (!str) return out;
  const re = /@@DPRMATHINLINE_(\d+)@@|@@DPRMATHBLOCK_(\d+)@@/g;
  let last = 0;
  let m;
  while ((m = re.exec(str)) !== null) {
    if (m.index > last) {
      out.push({ type: 'text', text: str.slice(last, m.index) });
    }
    if (m[1] !== undefined) {
      out.push({ type: 'mathInline', latex: mathInlines[Number(m[1])] || '' });
    } else if (m[2] !== undefined) {
      out.push({ type: 'mathInline', latex: mathBlocks[Number(m[2])] || '' });
    }
    last = re.lastIndex;
  }
  if (last < str.length) {
    out.push({ type: 'text', text: str.slice(last) });
  }
  return out;
}

function markedInlinesToAst(tokens, mathBlocks, mathInlines) {
  const out = [];
  if (!Array.isArray(tokens)) return out;

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    switch (tok.type) {
      case 'text': {
        if (tok.tokens?.length) {
          out.push(...markedInlinesToAst(tok.tokens, mathBlocks, mathInlines));
        } else {
          out.push(...expandPlaceholdersToInlines(decodeHtmlEntities(tok.text), mathBlocks, mathInlines));
        }
        break;
      }
      case 'escape':
        out.push({ type: 'text', text: decodeHtmlEntities(tok.text) });
        break;
      case 'strong':
        out.push({ type: 'strong', children: markedInlinesToAst(tok.tokens, mathBlocks, mathInlines) });
        break;
      case 'em':
        out.push({ type: 'em', children: markedInlinesToAst(tok.tokens, mathBlocks, mathInlines) });
        break;
      case 'del':
        out.push({ type: 'del', children: markedInlinesToAst(tok.tokens, mathBlocks, mathInlines) });
        break;
      case 'codespan':
        out.push({ type: 'code', text: decodeHtmlEntities(tok.text) });
        break;
      case 'br':
        out.push({ type: 'break' });
        break;
      case 'link':
        out.push({
          type: 'link',
          href: tok.href || '',
          children: tok.tokens?.length
            ? markedInlinesToAst(tok.tokens, mathBlocks, mathInlines)
            : [{ type: 'text', text: decodeHtmlEntities(tok.text || tok.href || '') }],
        });
        break;
      case 'image':
        out.push({ type: 'image', src: tok.href || '', alt: tok.text || '' });
        break;
      case 'html': {
        const raw = String(tok.raw || tok.text || '').trim();

        const anchorMatch =
          raw.match(/^<a\s+id=["']([^"']+)["']\s*><\/a>$/i) ||
          raw.match(/^<a\s+id=["']([^"']+)["']\s*>$/i);
        if (anchorMatch) {
          out.push({ type: 'bookmark', name: anchorMatch[1] });
          break;
        }
        if (/^<\/a>$/i.test(raw)) break;
        if (/^<br\s*\/?>$/i.test(raw)) {
          out.push({ type: 'break' });
          break;
        }

        // Pairwise inline HTML wrappers: <strong>, <em>, <u>, <sup>, <sub>
        const openTagMatch = raw.match(/^<(strong|b|em|i|u|sup|sub)>$/i);
        if (openTagMatch) {
          const tag = openTagMatch[1].toLowerCase();
          const closeRe = new RegExp(`^<\\/${tag}>$`, 'i');
          const innerToks = [];
          let j = i + 1;
          let depth = 1;
          const openRe = new RegExp(`^<${tag}>$`, 'i');
          while (j < tokens.length) {
            if (tokens[j].type === 'html') {
              const r = String(tokens[j].raw || '').trim();
              if (openRe.test(r)) depth++;
              else if (closeRe.test(r)) {
                depth--;
                if (depth === 0) break;
              }
            }
            innerToks.push(tokens[j]);
            j++;
          }
          if (j < tokens.length) {
            const typeMap = { strong: 'strong', b: 'strong', em: 'em', i: 'em', u: 'underline', sup: 'sup', sub: 'sub' };
            out.push({
              type: typeMap[tag],
              children: markedInlinesToAst(innerToks, mathBlocks, mathInlines),
            });
            i = j;
            break;
          }
        }

        // Single-token <sup>...</sup> or <strong>...</strong>
        const fullWrap = raw.match(/^<(strong|b|em|i|u|sup|sub)>([\s\S]*?)<\/\1>$/i);
        if (fullWrap) {
          const tag = fullWrap[1].toLowerCase();
          const typeMap = { strong: 'strong', b: 'strong', em: 'em', i: 'em', u: 'underline', sup: 'sup', sub: 'sub' };
          const subLex = marked.lexer(fullWrap[2], { gfm: true });
          const subInlines = subLex[0]?.tokens || [{ type: 'text', text: fullWrap[2] }];
          out.push({
            type: typeMap[tag],
            children: markedInlinesToAst(subInlines, mathBlocks, mathInlines),
          });
          break;
        }

        const stripped = raw.replace(/<[^>]+>/g, '');
        if (stripped) {
          out.push(...expandPlaceholdersToInlines(decodeHtmlEntities(stripped), mathBlocks, mathInlines));
        }
        break;
      }
      default:
        if (tok.tokens?.length) {
          out.push(...markedInlinesToAst(tok.tokens, mathBlocks, mathInlines));
        } else if (tok.text) {
          out.push(...expandPlaceholdersToInlines(decodeHtmlEntities(tok.text), mathBlocks, mathInlines));
        }
        break;
    }
  }
  return out;
}

function markedBlocksToAst(tokens, mathBlocks, mathInlines) {
  const blocks = [];
  for (const tok of tokens || []) {
    switch (tok.type) {
      case 'space':
        break;
      case 'heading':
        blocks.push({
          type: 'heading',
          depth: tok.depth || 1,
          children: markedInlinesToAst(tok.tokens || [{ type: 'text', text: tok.text }], mathBlocks, mathInlines),
        });
        break;
      case 'paragraph': {
        const trimmed = String(tok.text || '').trim();
        const bm = trimmed.match(/^@@DPRMATHBLOCK_(\d+)@@$/);
        if (bm) {
          blocks.push({ type: 'mathBlock', latex: mathBlocks[Number(bm[1])] || '' });
        } else {
          blocks.push({
            type: 'paragraph',
            children: markedInlinesToAst(tok.tokens || [{ type: 'text', text: tok.text }], mathBlocks, mathInlines),
          });
        }
        break;
      }
      case 'code':
        blocks.push({ type: 'code', lang: tok.lang || '', text: tok.text || '' });
        break;
      case 'blockquote':
        blocks.push({
          type: 'blockquote',
          blocks: markedBlocksToAst(tok.tokens || [], mathBlocks, mathInlines),
        });
        break;
      case 'list': {
        const items = (tok.items || []).map((it) => {
          const itemBlocks = [];
          for (const ch of it.tokens || []) {
            if (ch.type === 'text') {
              const trimmed = String(ch.text || '').trim();
              const bm = trimmed.match(/^@@DPRMATHBLOCK_(\d+)@@$/);
              if (bm) {
                itemBlocks.push({ type: 'mathBlock', latex: mathBlocks[Number(bm[1])] || '' });
              } else {
                itemBlocks.push({
                  type: 'paragraph',
                  children: markedInlinesToAst(ch.tokens || [{ type: 'text', text: ch.text }], mathBlocks, mathInlines),
                });
              }
            } else {
              itemBlocks.push(...markedBlocksToAst([ch], mathBlocks, mathInlines));
            }
          }
          if (itemBlocks.length === 0 && it.text) {
            itemBlocks.push({
              type: 'paragraph',
              children: expandPlaceholdersToInlines(decodeHtmlEntities(it.text), mathBlocks, mathInlines),
            });
          }
          return { blocks: itemBlocks };
        });
        blocks.push({
          type: 'list',
          ordered: Boolean(tok.ordered),
          start: Number.isFinite(tok.start) ? tok.start : 1,
          items,
        });
        break;
      }
      case 'table': {
        const aligns = tok.align || [];
        const headers = tok.header?.length
          ? [
              tok.header.map((c, idx) => ({
                isHeader: true,
                align: aligns[idx] || 'left',
                blocks: [
                  {
                    type: 'paragraph',
                    children: markedInlinesToAst(c.tokens || [{ type: 'text', text: c.text || '' }], mathBlocks, mathInlines),
                  },
                ],
              })),
            ]
          : [];
        const rows = (tok.rows || []).map((r) =>
          r.map((c, idx) => ({
            isHeader: false,
            align: aligns[idx] || 'left',
            blocks: [
              {
                type: 'paragraph',
                children: markedInlinesToAst(c.tokens || [{ type: 'text', text: c.text || '' }], mathBlocks, mathInlines),
              },
            ],
          }))
        );
        blocks.push({ type: 'table', headers, rows, aligns });
        break;
      }
      case 'hr':
        blocks.push({ type: 'hr' });
        break;
      case 'html': {
        const raw = String(tok.raw || tok.text || '').trim();
        const anchorMatch = raw.match(/<a\s+id=["']([^"']+)["']\s*><\/a>/i);
        if (anchorMatch) {
          const rest = raw.replace(/<a\s+id=["'][^"']+["']\s*><\/a>/i, '').trim();
          const children = [{ type: 'bookmark', name: anchorMatch[1] }];
          if (rest) {
            const restLex = marked.lexer(rest, { gfm: true });
            children.push(...markedInlinesToAst(restLex[0]?.tokens || [{ type: 'text', text: rest }], mathBlocks, mathInlines));
          }
          blocks.push({ type: 'paragraph', children });
        }
        break;
      }
      default:
        if (tok.tokens?.length) {
          blocks.push(...markedBlocksToAst(tok.tokens, mathBlocks, mathInlines));
        } else if (tok.text) {
          blocks.push({
            type: 'paragraph',
            children: expandPlaceholdersToInlines(decodeHtmlEntities(tok.text), mathBlocks, mathInlines),
          });
        }
        break;
    }
  }
  return blocks;
}

export async function convertMarkdownToDocx(markdown, options = {}) {
  const { text, mathBlocks, mathInlines } = preprocessMarkdown(markdown);
  const tokens = marked.lexer(text, {
    gfm: true,
    breaks: Boolean(options.preserveLineBreaks),
  });
  const astBlocks = markedBlocksToAst(tokens, mathBlocks, mathInlines);
  const result = await compileAstToDocx(astBlocks, options);
  return {
    ...result,
    stats: {
      ...result.stats,
      mathBlocks: mathBlocks.length,
      mathInlines: mathInlines.length,
    },
  };
}
