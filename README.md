<div align="center">

# 📄 DeepResearchtoWord

**将 Gemini Deep Research 报告、交互式图表与对话 100% 本地高保真导出为原生 Word (`.docx`) 与 Markdown (`.md`)**

*Export Gemini Deep Research reports, interactive charts, and conversations to native Word (`.docx`) & Markdown (`.md`) — 100% locally in your browser.*

[![Chrome MV3](https://img.shields.io/badge/Chrome-Manifest%20V3-4285F4?style=flat-square&logo=googlechrome&logoColor=white)](#安装指南)
[![100% Local](https://img.shields.io/badge/Privacy-100%25%20Local%20Offline-10B981?style=flat-square)](#隐私与安全)
[![Zero API Key](https://img.shields.io/badge/API%20Key-Not%20Required-F59E0B?style=flat-square)](#核心特性)
[![License: MIT](https://img.shields.io/badge/License-MIT-6366F1?style=flat-square)](./LICENSE)

</div>

---

## ✨ 为什么做 DeepResearchtoWord？

Gemini Deep Research 能生成极具深度的长篇研究报告，但官方自带的「导出到 Google Docs」经常面临**响应慢、排版走样、公式错乱、交互式图表丢失**等问题；而市面上许多转换工具又需要上传文档到远程服务器或付费配置 API Key。

**DeepResearchtoWord** 在浏览器本地直接将 Gemini 实时渲染的 DOM 编译为原生 OOXML (`.docx`)，做到**零外发、零费用、零延迟、所见即所得**：

- 🔒 **100% 本地离线生成**：不依赖任何外部后端或 API Key，文档内容永远不会离开你的电脑。
- 📊 **独家攻克交互式图表导出**：自动等待 Gemini Deep Research 懒加载的 `<web-preview>` 跨源交互图表展开并高清截取，支持超长信息图自动多段滚动与无缝拼接，彻底告别空白与占位符。
- 🧮 **原生可编辑 Word 数学公式 (OMML)**：基于 KaTeX → MathML → OMML 管线并内置 XML 严格校验，行内/块级公式在 Word 中可直接双击编辑，绝不出现图片公式或文档损坏。
- 📑 **完整保留 Deep Research 学术排版**：H1–H6 导航大纲、跨页重复表头与斑马纹表格、嵌套列表、代码块、引用块，以及**可点击跳转的文内 `[1]` 上标引用与文末参考来源**。
- 🎨 **高度可控的中文排版体验**：解决 Word 默认网格行距虚高、中英文字体混杂等痛点，内置 3 套文档预设、5 种统一字体与 3 档行距，支持一键同步导出 `.docx` 与 `.md`。
- ⚡ **轻量抗卡顿**：全局合并为单一节流 `MutationObserver`，在 Gemini 长文流式输出时不拖慢页面。

---

## 🚀 功能一览

| 使用场景 | 触发入口 | 支持格式 | 亮点能力 |
| :--- | :--- | :---: | :--- |
| **Deep Research / Canvas 报告** | 报告顶部快捷按钮 **「导出 Word / 导出 MD」** & 原生导出菜单 | `.docx` / `.md` | DOM 直出无损 AST、交互式长图无缝拼接、文内引用双向跳转、参考来源汇总 |
| **单条回复导出** | 每条 Gemini 回复下方操作栏 &「更多」菜单 | `.docx` / `.md` | 精准提取单条回复的表格、公式、图片与代码 |
| **整段对话 / 勾选导出** | 对话顶部操作菜单 & 扩展弹窗 | `.docx` / `.md` | 自动滚动加载历史对话，可视化自由勾选问题与回答批量导出 |
| **公开分享页导出** | `gemini.google.com/share/*` 页面 | `.docx` / `.md` | 直接导出他人分享的 Gemini 对话内容 |
| **公式一键复制** | 页面中点击任意行内/块级公式 | MathML / LaTeX | 支持一键复制为 Word 可直接粘贴的原生 MathML 或 LaTeX 源码 |
| **手动 Markdown 转 Word** | 扩展弹窗「手动转换」页签 | `.docx` | 任意 Markdown 文本粘贴即转原生 Word（兼容中文全角标点紧邻粗体） |

---

## 🎨 排版自定义

点击浏览器工具栏的 **DeepResearchtoWord** 图标即可随时调整：

- **排版预设**：`Gemini 现代报告` / `学术论文` / `经典商务`
- **全局统一字体**：`微软雅黑` / `等线` / `宋体` / `仿宋` / `楷体`（正文、标题、表格、列表、页脚全局统一）
- **行距控制**：`紧凑 (1.25x)` / `标准 (1.5x)` / `宽松 (1.75x)`（自动禁用 Word 网格对齐膨胀）
- **细节开关**：页脚页码、Deep Research 参考来源、未引用来源、去除分割线/Emoji、关闭自动编号等

---

## 📦 安装指南

### 方式一：下载 Release 压缩包直接安装（最简单，无需 Node.js）

1. 前往 [Releases 页面](https://github.com/aazurt/DeepResearchtoWord/releases/latest) 下载 `DeepResearchtoWord-v1.0.0.zip` 并解压到一个固定文件夹；
2. 在 Chrome 地址栏打开 `chrome://extensions/`；
3. 开启右上角的 **「开发者模式」**；
4. 点击左上角 **「加载已解压的扩展程序」**，选择刚刚解压出来的文件夹；
5. 刷新已打开的 [gemini.google.com](https://gemini.google.com/) 页面即可使用！

### 方式二：从源码自行构建

需要 Node.js 18+ 环境：

```bash
git clone https://github.com/aazurt/DeepResearchtoWord.git
cd DeepResearchtoWord
npm install
npm run build
```

构建完成后，在 `chrome://extensions/` 开启「开发者模式」并选择生成的 **`dist`** 文件夹加载即可。

> 💡 **小提示**：导出包含多张 `<web-preview>` 交互式图表的 Deep Research 报告时，页面会自动短暂滚动以唤醒懒加载图表并完成高清拼接，结束后自动恢复你原本的阅读位置，期间请勿切换标签页。

---

## 🛠️ 开发与测试

```bash
# 安装依赖
npm install

# 打包 Chrome MV3 扩展到 dist/
npm run build

# 运行自动化校验（测试 3 套预设 + Direct AST + OMML 公式 + 图片关系 + XML 合法性）
npm test
```

### 项目结构

```text
DeepResearchtoWord/
├── build.mjs                      # esbuild 打包与扩展图标构建脚本
├── src/
│   ├── manifest.json              # Chrome Manifest V3 清单
│   ├── background/
│   │   └── background.js          # Service Worker（跨源图片代理、限频视口裁切）
│   ├── content/
│   │   ├── contentMain.js         # 内容脚本入口、事件总线与节流 Observer
│   │   ├── extractGemini.js       # 可见面板精准定位 & Live DOM → AST 无损解析
│   │   ├── captureWebPreview.js   # <web-preview> 懒加载唤醒、白帧检测与长图拼接
│   │   ├── injectCanvas.js        # Deep Research / Canvas 顶部快捷按钮与菜单注入
│   │   ├── injectMessage.js       # 单条回复导出入口
│   │   ├── injectConversation.js  # 整段对话自动加载与可视化勾选导出
│   │   ├── injectShare.js         # 公开分享页导出入口
│   │   ├── copyMath.js            # 点击公式快捷复制（MathML / LaTeX）
│   │   ├── notifications.js       # 轻量 Toast 提示组件
│   │   └── gemini.css             # 适配 Gemini 浅色/深色主题的 UI 样式
│   ├── docx/
│   │   ├── astToDocx.js           # Document AST → 原生 OOXML (.docx) 编译器
│   │   ├── markdownToDocx.js      # Markdown → AST → DOCX（含中文粗体边界修复）
│   │   ├── styles.js              # 排版预设、统一字体与行距样式表生成
│   │   ├── xml.js                 # OOXML 段落、表格、代码块、图片绘图构建器
│   │   └── imageFetcher.js        # 绕过 CSP 的图片获取、二进制尺寸解析与 SVG 栅格化
│   ├── popup/                     # 扩展弹窗（一键导出 / 排版设置 / 手动转换 / 公式复制）
│   ├── shared/
│   │   ├── math.js                # KaTeX → MathML → OMML 转换与 XML 转义净化
│   │   ├── settings.js            # 配置项默认值与 chrome.storage.sync 读写
│   │   └── utils.js               # 国际化、文件名生成与本地下载触发
│   └── _locales/                  # 中 / 英双语国际化文案
└── test/
    └── verify-docx.mjs            # 自动化 .docx 结构、XML 与关系完整性测试
```

---

## 🔒 隐私与安全

- **零数据上传**：扩展不会向任何第三方服务器发送你的对话记录、研究报告或个人数据。
- **权限透明**：
  - `storage`：仅用于保存你的排版预设、字体、行距等本地偏好设置；
  - `activeTab` / `scripting` / `<all_urls>`：仅用于向 Gemini 页面注入导出按钮，以及在点击导出时对页面内跨源图表与图片执行本地截取和代理拉取（全部在浏览器内存中打包为 `.docx`）。

---

## 📄 开源协议

本项目基于 [MIT License](./LICENSE) 开源，欢迎 Star、提 Issue 与提交 Pull Request！
