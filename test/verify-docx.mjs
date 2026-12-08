/**
 * Automated verification for DeepResearchtoWord local DOCX engine.
 * Generates real .docx files from a realistic Gemini Deep Research report containing:
 * - H1-H4 headings
 * - Rich inline formatting (bold, italic, inline code, links, strikethrough)
 * - Deep Research clickable superscript citations [1] -> #ref-1 bookmarks
 * - Inline & Display LaTeX math (fractions, summations, matrices, CJK \text{}, percentages)
 * - Complex GFM tables with math, bold, links, and citations inside cells
 * - Nested bullet & ordered lists (including multiple separate ordered lists)
 * - Code blocks & blockquotes
 * - Embedded PNG image (1x1 data URL)
 * Validates ZIP structure, well-formedness of EVERY XML part, and relationship integrity.
 */

import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { compileAstToDocx } from '../src/docx/astToDocx.js';
import { parseImageBinaryInfo } from '../src/docx/imageFetcher.js';
import { convertMarkdownToDocx } from '../src/docx/markdownToDocx.js';

const TINY_PNG_DATA_URL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const SAMPLE_DEEP_RESEARCH_MD = `# 2026年全球生成式AI推理芯片市场深度研究报告

## 1. 执行摘要

**核心结论（2026）：**截至 2026 年，全球 AI 推理算力需求已超过训练算力<sup>[[1]](#ref-1)</sup>。这表明**“算力瓶颈”**正在缓解，典型大模型的单 Token 推理成本下降了 **78.4%**，其中关键驱动因素包括 *FP4 量化*、~~旧一代内存瓶颈的缓解~~ 以及 ` + '`KV-Cache`' + ` 压缩技术<sup>[[2]](#ref-2)</sup>。

> 行业核心结论：推理芯片的竞争正从单纯的峰值算力（FLOPS）转向「单位瓦特有效 Token 吞吐量」与内存带宽综合效率。

## 2. 核心技术指标与数学模型

推理吞吐量与显存带宽的关系可表示为行内公式 $T = \\frac{B_{\\text{mem}}}{2 \\cdot P_{\\text{active}}}$，其中成本约为 $100 到 $200 每百万 Token（确保货币符号不被误判为公式）。

综合性价比指标定义如下：

$$
\\text{综合能效} = \\sum_{i=1}^{n} \\frac{\\alpha_i \\cdot \\text{Throughput}_i}{\\text{Power}_i} \\times 100\\%
$$

矩阵乘法分块示意：

$$
\\begin{pmatrix} a_{11} & a_{12} \\\\ a_{21} & a_{22} \\end{pmatrix} \\cdot \\begin{pmatrix} x_1 \\\\ x_2 \\end{pmatrix} = \\begin{pmatrix} y_1 \\\\ y_2 \\end{pmatrix}
$$

## 3. 主流推理芯片对比表

| 厂商与型号 | 制程工艺 | 显存带宽 | 典型公式指标 | 生态成熟度 |
| :--- | :---: | :---: | :---: | ---: |
| **NVIDIA B200**<sup>[[1]](#ref-1)</sup> | 4nm | 8.0 TB/s | $O(N \\log N)$ | 极高 |
| **Google TPU v6e** | 3nm | 3.2 TB/s | $\\eta = 92\\%$ | 高（[官方文档](<https://cloud.google.com/tpu>)） |
| **AMD MI350X** | 3nm | 6.4 TB/s | ` + '`ROCm 7.0`' + ` | 中高 |

## 4. 关键趋势分析

### 4.1 架构演进清单

1. 异构封装与 HBM4 普及
   - 堆栈层数提升至 16-Hi
   - 带宽密度突破 2 TB/s 每颗
2. 端云协同推理加速
   1. 端侧 NPU 承接低延迟草稿模型
   2. 云端集群负责高精度校验

### 4.2 第二组独立有序列表（验证编号重新从 1 开始）

1. 第一项应重新从 1 开始编号
2. 第二项编号为 2

\`\`\`python
def calc_efficiency(tokens_per_sec: float, watts: float) -> float:
    """Compute tokens/sec per watt."""
    return round(tokens_per_sec / watts, 3)
\`\`\`

![示例图表](${TINY_PNG_DATA_URL})

---

## 参考来源

<a id="ref-1"></a>1. [Global AI Inference Chip Market Outlook 2026](<https://example.com/report/ai-chips-2026>) — *example.com*

<a id="ref-2"></a>2. [KV-Cache Compression Survey](<https://arxiv.org/abs/2601.00001>) — *arxiv.org*
`;

/**
 * Lightweight strict XML well-formedness checker (stack-based tag matcher + invalid attr/char checks).
 */
function assertWellFormedXml(xmlStr, partName) {
  assert.ok(xmlStr.startsWith('<?xml'), `${partName}: must start with XML declaration`);
  assert.ok(!/[\x00-\x08\x0B\x0C\x0E-\x1F]/.test(xmlStr), `${partName}: contains illegal XML 1.0 control chars`);
  assert.ok(!xmlStr.includes('m:val="undefined"'), `${partName}: contains invalid m:val="undefined"`);

  // Ensure <w:rPr> never precedes <m:rPr> inside <m:r>
  assert.ok(!/<m:r>\s*<w:rPr/.test(xmlStr), `${partName}: <w:rPr> precedes <m:rPr> inside <m:r>`);

  // Strip XML declaration and comments
  const cleaned = xmlStr
    .replace(/<\?xml[\s\S]*?\?>/g, '')
    .replace(/<!--[\s\S]*?-->/g, '');

  const stack = [];
  const tagRe = /<\/?([a-zA-Z_][\w:.-]*)(?:\s+[^<>]*?)?\/?>/g;
  let m;
  while ((m = tagRe.exec(cleaned)) !== null) {
    const full = m[0];
    const name = m[1];
    if (full.endsWith('/>')) continue;
    if (full.startsWith('</')) {
      const top = stack.pop();
      assert.equal(top, name, `${partName}: mismatched closing tag </${name}>, expected </${top}>`);
    } else {
      stack.push(name);
    }
  }
  assert.equal(stack.length, 0, `${partName}: unclosed XML tags: ${stack.join(', ')}`);
}

async function run() {
  for (const preset of ['gemini', 'academic', 'business']) {
    const { uint8Array, stats } = await convertMarkdownToDocx(SAMPLE_DEEP_RESEARCH_MD, {
      stylePreset: preset,
      showPageNumbers: true,
      stripHorizontalRules: false,
      stripEmoji: false,
      preserveLineBreaks: false,
      plainTextNumbering: false,
      documentTitle: '2026年全球生成式AI推理芯片市场深度研究报告',
    });

    assert.ok(uint8Array.length > 4000, `${preset}: generated DOCX seems too small`);
    // Verify ZIP magic bytes PK\x03\x04
    assert.equal(uint8Array[0], 0x50);
    assert.equal(uint8Array[1], 0x4b);

    const zip = await JSZip.loadAsync(uint8Array);
    const requiredParts = [
      '[Content_Types].xml',
      '_rels/.rels',
      'docProps/core.xml',
      'docProps/app.xml',
      'word/document.xml',
      'word/styles.xml',
      'word/numbering.xml',
      'word/settings.xml',
      'word/footer1.xml',
      'word/_rels/document.xml.rels',
      'word/media/image1.png',
    ];

    for (const part of requiredParts) {
      assert.ok(zip.file(part), `${preset}: missing required part ${part}`);
    }

    // Validate well-formedness of EVERY XML & .rels part in the archive
    for (const filename of Object.keys(zip.files)) {
      if (filename.endsWith('.xml') || filename.endsWith('.rels')) {
        const xml = await zip.file(filename).async('string');
        assertWellFormedXml(xml, `${preset}:${filename}`);
      }
    }

    const docXml = await zip.file('word/document.xml').async('string');
    const relsXml = await zip.file('word/_rels/document.xml.rels').async('string');

    // Verify key features exist inside document.xml
    assert.ok(docXml.includes('<w:pStyle w:val="Heading1"/>'), 'Missing Heading1');
    assert.ok(docXml.includes('<w:pStyle w:val="Heading2"/>'), 'Missing Heading2');
    assert.ok(docXml.includes('<m:oMathPara>'), 'Missing display OMML equation');
    assert.ok(docXml.includes('<m:oMath>'), 'Missing inline OMML equation');
    assert.ok(docXml.includes('$100 到 $200'), 'Currency text was wrongly consumed as math');
    assert.ok(docXml.includes('<w:tblHeader/>'), 'Missing repeating table header');
    assert.ok(docXml.includes('<w:hyperlink w:anchor="ref-1">'), 'Missing internal citation hyperlink');
    assert.ok(docXml.includes('<w:bookmarkStart w:id="1" w:name="ref-1"/>'), 'Missing reference bookmark');
    assert.ok(docXml.includes('<w:drawing>'), 'Missing embedded image drawing');
    assert.ok(relsXml.includes('https://example.com/report/ai-chips-2026'), 'Missing external reference URL');
    assert.ok(relsXml.includes('media/image1.png'), 'Missing image relationship');

    // Verify CJK flanking bold rendered cleanly with ZERO raw ** asterisks
    assert.ok(!docXml.includes('**核心结论'), `${preset}: CJK bold failed and leaked raw **`);
    assert.ok(!docXml.includes('**“算力瓶颈”**'), `${preset}: CJK quoted bold failed and leaked raw **`);
    assert.ok(docXml.includes('核心结论（2026）：'), `${preset}: CJK bold text missing`);
    assert.ok(docXml.includes('“算力瓶颈”'), `${preset}: CJK quoted bold text missing`);

    // Verify all referenced r:id / r:embed in document.xml are valid rIdN and exist in document.xml.rels
    const referencedRids = new Set();
    for (const match of docXml.matchAll(/r:(?:id|embed)="([^"]*)"/g)) {
      const rid = match[1];
      assert.match(rid, /^rId\d+$/, `${preset}: invalid relationship attribute value "${rid}"`);
      referencedRids.add(rid);
    }
    assert.ok(referencedRids.size >= 2, `${preset}: expected at least hyperlink + image relationships`);
    for (const rid of referencedRids) {
      assert.ok(relsXml.includes(`Id="${rid}"`), `${preset}: dangling relationship reference ${rid}`);
    }
    // Specifically verify every <a:blip r:embed="..."> resolves to a real word/media/* file
    const blipEmbeds = [...docXml.matchAll(/<a:blip[^>]*r:embed="([^"]*)"/g)].map((m) => m[1]);
    assert.ok(blipEmbeds.length >= 1, `${preset}: missing <a:blip r:embed="...">`);
    for (const rid of blipEmbeds) {
      const relMatch = relsXml.match(new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`));
      assert.ok(relMatch, `${preset}: image rel ${rid} missing in document.xml.rels`);
      assert.ok(zip.file(`word/${relMatch[1]}`), `${preset}: media part word/${relMatch[1]} missing in ZIP`);
    }

    console.log(
      `[PASS] preset=${preset} size=${uint8Array.length}B mathBlocks=${stats.mathBlocks} mathInlines=${stats.mathInlines} links=${stats.hyperlinks} images=${stats.images} orderedLists=${stats.orderedLists}`
    );

    if (preset === 'gemini') {
      const outPath = path.join(process.cwd(), 'test', 'sample_output.docx');
      fs.writeFileSync(outPath, uint8Array);
      console.log(`Sample DOCX written to: ${outPath}`);
    }
  }
  // Also test direct DOM-AST -> DOCX compilation (multi-paragraph table cell + colSpan + citation + OMML)
  const astBlocks = [
    { type: 'heading', depth: 1, children: [{ type: 'text', text: 'Direct AST 深度研究报告验证' }] },
    {
      type: 'paragraph',
      children: [
        { type: 'strong', children: [{ type: 'text', text: '核心发现（无损直出）：' }] },
        { type: 'text', text: '金额 $100M 至 $200M 保持纯文本，仅真实公式转换：' },
        { type: 'mathInline', latex: '\\frac{a+b}{c} (\\text{当 } x < y \\text{ 且 } y > 0)' },
        { type: 'citation', index: 1, anchor: 'ref-1' },
      ],
    },
    {
      type: 'table',
      headers: [[
        { isHeader: true, colSpan: 2, blocks: [{ type: 'paragraph', children: [{ type: 'text', text: '合并表头（2列）' }] }] },
      ]],
      rows: [[
        {
          isHeader: false,
          blocks: [
            { type: 'paragraph', children: [{ type: 'strong', children: [{ type: 'text', text: '第一段：' }] }, { type: 'text', text: '多段落单元格' }] },
            { type: 'list', ordered: false, items: [{ blocks: [{ type: 'paragraph', children: [{ type: 'text', text: '单元格内列表项' }] }] }] },
          ],
        },
        {
          isHeader: false,
          blocks: [{ type: 'paragraph', children: [{ type: 'text', text: '右列内容' }] }],
        },
      ]],
    },
    {
      type: 'image',
      src: TINY_PNG_DATA_URL,
      alt: 'Direct AST Chart',
      widthPx: 470,
      heightPx: 900,
    },
    {
      type: 'paragraph',
      children: [
        { type: 'bookmark', name: 'ref-1' },
        { type: 'text', text: '1. ' },
        { type: 'link', href: 'https://example.com', children: [{ type: 'text', text: 'Example Source' }] },
      ],
    },
  ];

  const astRes = await compileAstToDocx(astBlocks, { stylePreset: 'gemini', fontFamily: 'yahei', documentTitle: 'Direct AST Test' });
  const astZip = await JSZip.loadAsync(astRes.uint8Array);
  for (const filename of Object.keys(astZip.files)) {
    if (filename.endsWith('.xml') || filename.endsWith('.rels')) {
      assertWellFormedXml(await astZip.file(filename).async('string'), `ast:${filename}`);
    }
  }
  const astDocXml = await astZip.file('word/document.xml').async('string');
  const astRelsXml = await astZip.file('word/_rels/document.xml.rels').async('string');
  const astNumXml = await astZip.file('word/numbering.xml').async('string');
  const astFtrXml = await astZip.file('word/footer1.xml').async('string');
  assert.ok(!astDocXml.includes('r:embed="undefined"'), 'AST image r:embed is undefined!');
  const astBlipMatch = astDocXml.match(/<a:blip[^>]*r:embed="(rId\d+)"/);
  assert.ok(astBlipMatch, 'AST embedded image blip missing valid rId');
  assert.ok(astRelsXml.includes(`Id="${astBlipMatch[1]}"`), 'AST image rel missing in document.xml.rels');
  assert.ok(astZip.file('word/media/image1.png'), 'AST image1.png missing in ZIP');
  assert.ok(astDocXml.includes('<w:gridSpan w:val="2"/>'), 'AST table colSpan missing');
  assert.ok(astDocXml.includes('$100M 至 $200M'), 'AST currency corrupted');
  assert.ok(astDocXml.includes('<m:oMath>'), 'AST inline OMML missing');
  assert.ok(astDocXml.includes('<w:hyperlink w:anchor="ref-1">'), 'AST citation link missing');
  assert.ok(astDocXml.includes('w:ascii="Microsoft YaHei" w:hAnsi="Microsoft YaHei" w:eastAsia="Microsoft YaHei"'), 'Unified YaHei font missing in document.xml');
  assert.ok(astNumXml.includes('w:eastAsia="Microsoft YaHei"'), 'Unified YaHei font missing in numbering.xml');
  assert.ok(astFtrXml.includes('w:eastAsia="Microsoft YaHei"'), 'Unified YaHei font missing in footer1.xml');

  // Verify PNG binary dimension parser works with zero DOM
  const pngBytes = Buffer.from(TINY_PNG_DATA_URL.split(',')[1], 'base64');
  const binInfo = parseImageBinaryInfo(new Uint8Array(pngBytes));
  assert.deepEqual(binInfo, { ext: 'png', widthPx: 1, heightPx: 1 });

  console.log(`[PASS] direct-ast size=${astRes.uint8Array.length}B links=${astRes.stats.hyperlinks} pngBinaryInfo=OK`);
}

run().catch((err) => {
  console.error('[FAIL]', err);
  process.exit(1);
});
