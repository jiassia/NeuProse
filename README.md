<p align="center">
  <img src=".github/readme/banner.jpg" width="100%" alt="NeuProse：AI 原生驱动的开源办公套件" />
</p>

<h1 align="center">NeuProse</h1>

<p align="center">
  <b>AI 原生驱动的开源办公套件</b><br />
  文档 · 表格 · 演示 · PDF · Markdown · LaTeX，六个编辑器由同一个 Agent 驱动
</p>

<p align="center">
  <a href="https://github.com/jiassia/NeuProse/releases"><b>下载</b></a> ·
  <a href="#-截图">截图</a> ·
  <a href="#-主要特性">主要特性</a> ·
  <a href="#-参与开发">参与开发</a> ·
  <a href="https://github.com/jiassia/NeuProse/issues">反馈</a>
</p>

<p align="center">
  <sub>Windows · macOS · Linux · 简体中文 / 繁體中文 / English · 浅色 / 深色主题 · Apache-2.0 开源</sub>
</p>

---

NeuProse 把六个编辑器和同一个 AI Agent 放在同一个工作区。直接打开文件或文件夹，就能编辑文档、表格、演示等文件，也能让 Agent 查找资料、提炼内容或起草修改。修改可以逐项审阅，Word、Excel 和 PowerPoint 文件仍按原生格式保存。

<table>
  <tr>
    <td width="33%" valign="top"><b>🤖 AI 原生</b><br /><sub>Agent 直接读目录、读文件、改文档，每一步都记录在对话里，修改逐项可审阅、可撤销。</sub></td>
    <td width="33%" valign="top"><b>📁 文件夹即工作区</b><br /><sub>会话、任务和成果都归属一个文件夹，切换文件、关闭标签，对话照常继续。</sub></td>
    <td width="33%" valign="top"><b>💾 原生格式</b><br /><sub>保存时只重写改过的部分，其余逐字节保留，原文件的格式与对象不受影响。</sub></td>
  </tr>
  <tr>
    <td width="33%" valign="top"><b>✍️ 灰字补全</b><br /><sub>Word、Markdown、LaTeX 中边写边出现续写建议，<code>Tab</code> 采纳。</sub></td>
    <td width="33%" valign="top"><b>📐 一键排版</b><br /><sub>在文档编辑器里选择公文、通用期刊或具体期刊模板，应用到全文。</sub></td>
    <td width="33%" valign="top"><b>🔓 完全开源</b><br /><sub>Apache-2.0 协议，支持 30 多家模型服务商与任意 OpenAI 兼容地址。</sub></td>
  </tr>
</table>

# 🌠 截图

**主页：选择文件夹，在中央输入框直接发起任务**

<img src=".github/readme/home-light.png" width="100%" alt="NeuProse 主页" />

**工作区与 Agent：左侧是真实的文件树，右侧是这个文件夹的 Agent 会话**

<img src=".github/readme/workspace-agent.png" width="100%" alt="工作区与 Agent" />

**编辑器与深色主题**

<table>
  <tr>
    <td width="50%" align="center"><img src=".github/readme/sheets.png" alt="表格" /><br /><b>表格</b> · <sub>数字格式、汇总行、原生图表</sub></td>
    <td width="50%" align="center"><img src=".github/readme/slides.png" alt="演示" /><br /><b>演示</b> · <sub>高保真渲染、元素级编辑</sub></td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src=".github/readme/pdf.png" alt="PDF" /><br /><b>PDF</b> · <sub>缩略图导航、批注、格式转换</sub></td>
    <td width="50%" align="center"><img src=".github/readme/home-dark.png" alt="深色主题" /><br /><b>深色主题</b> · <sub>界面随主题切换，文档内容保持原样</sub></td>
  </tr>
</table>

# 🌟 主要特性

## AI Agent

- 🤖 Agent 按需列目录、读取 Markdown / Word / PDF / 表格，再把新文件写回工作区，每一步都记录在对话里。
- ✍️ 读取与修改当前打开的文档、表格、演示、Markdown、LaTeX，修改逐项展示，可比较、采纳、忽略和撤销。
- 🔗 回答中的引用可点击，直接跳到 PDF 页码、Word 原文或表格单元格。
- 🧠 起草提纲、长文、论文、方案时自动使用「长文规划」模型，日常改写使用「写作」模型，无需手动切换。
- 🔌 支持技能（Skill）、MCP 工具与自定义工具；执行审批分为每次询问、自动审批、全部放行三档。

## 文件夹工作区

- 📁 一个文件夹就是一个工作区，会话、任务和成果都归属这个文件夹。
- 🔄 切换文件、切换编辑器或关闭全部标签，会话、草稿和运行中的任务保持不变。
- 🗂️ 同一文件夹可以有多条会话；切换文件夹后，原任务在后台继续并写回原文件夹。
- 📝 新建成果默认写入工作区根目录，不覆盖同名文件，新文件立即出现在文件树中。

## 六个编辑器

| 编辑器 | 能力 |
|---|---|
| 📄 **文档** | 分页排版、页眉页脚、脚注、目录、批注、修订、邮件合并，中文排版与一键套用模板 |
| 📊 **表格** | 公式、条件格式、筛选排序、冻结窗格、数据透视与图表，支持 `.xlsx` `.xls` `.csv` `.ods` |
| 🎞️ **演示** | 主题与母版逐级继承，文本、形状、图片、表格、图表、SmartArt 元素级编辑，图片转 PPT |
| 📕 **PDF** | 目录、缩略图、全文搜索、批注、签名、表单填写，本地转换为文档 / 表格 / 演示 |
| 🧾 **Markdown** | 表格、代码块、数学公式、Mermaid 图、脚注，导出为 Word 与 HTML |
| ∑ **LaTeX** | 多文件工程、大纲、BibTeX、编译与错误定位、源码与 PDF 双向跳转 |

`.doc` `.xls` `.ppt` `.hwp` `.odt` 等旧格式在本地转换后编辑。

## 写作辅助

- ⌨️ 文档、Markdown、LaTeX 中停顿片刻即出现灰字续写，`Tab` 采纳，继续输入或按 `Esc` 忽略。
- 🈶 输入法组字期间不触发、不抢按键。
- ⚙️ 补全服务可单独选择：DeepSeek FIM、Mistral Codestral、Sapling，或任意已配置的模型。

## 模型与服务

- ☁️ Claude、OpenAI、Gemini、DeepSeek、Kimi、GLM、Qwen、Doubao、MiniMax、Grok、Mistral、OpenRouter、SiliconFlow 等 30 多家服务商，或任意 OpenAI 兼容地址。
- 🔍 联网搜索：Serper、Tavily、Exa、Firecrawl 等。
- 🎨 生图与看图：OpenAI、Gemini、Doubao、GLM、Qwen、Stability、BFL 等。
- 🔒 文档在本地处理，只有你发起的 AI 任务会把相关内容发送给所选服务商。

## 命令行

- 🖥️ `neuprose` 命令行与应用共用同一套文档引擎，可查看、转换、创建和结构化修改文档，`--json` 输出便于脚本调用。
- 🧩 内置技能 `skills/neuprose` 与 `skills/neuprose-ppt` 可直接交给其他 Agent 使用。

# 🤝 参与开发

欢迎提交代码、问题反馈、文档与翻译。

1. 准备环境：Windows 10 / 11（x64）、Node.js ≥ 22.12、npm ≥ 10。
2. 安装依赖并启动开发模式：

   ```bash
   npm install
   npm run dev
   ```

3. 构建并启动：

   ```bash
   npm run build:all
   npx electron apps/shell
   ```

4. 提交前运行检查：

   ```bash
   npm run typecheck
   npm run lint
   npm run check:theme-colors
   ```

5. 打包 Windows 安装包：

   ```bash
   npm run dist:win
   ```

   Windows 安装包在 Windows 构建，macOS 和 Linux 安装包在对应系统构建。各平台下载见 [GitHub Releases](https://github.com/jiassia/NeuProse/releases)。

修改 `apps/*/src/main` 或 preload 后需要重新构建。界面颜色、多语言与组件约定见 [`packages/ui/src/DESIGN-SYSTEM.md`](packages/ui/src/DESIGN-SYSTEM.md)。

# 🙏 致谢

感谢下面这些项目：

| 类别 | 项目 |
|---|---|
| 办公套件 | [GenOffice](https://github.com/genspark-ai/genoffice) · [ONLYOFFICE](https://github.com/ONLYOFFICE/DocumentServer) · [LibreOffice](https://www.libreoffice.org/) · [Collabora Online](https://github.com/CollaboraOnline/online) · [WPS Office](https://www.wps.cn/) |
| 表格与文档 | [Univer](https://github.com/dream-num/univer) · [Tiptap](https://github.com/ueberdosis/tiptap) · [CodeMirror](https://github.com/codemirror/dev) · [docx](https://github.com/dolanmiu/docx) · [python-docx](https://github.com/python-openxml/python-docx) · [Pandoc](https://github.com/jgm/pandoc) · [Notion](https://www.notion.so/) |
| 排版与字体 | [harfbuzzjs](https://github.com/harfbuzz/harfbuzzjs) · [opentype.js](https://github.com/opentypejs/opentype.js) |
| PDF | [PDF.js](https://github.com/mozilla/pdf.js) · [EmbedPDF](https://github.com/embedpdf/embed-pdf-viewer) · [pdf-lib](https://github.com/Hopding/pdf-lib) |
| LaTeX 与公式 | [Overleaf](https://github.com/overleaf/overleaf) · [TeXstudio](https://github.com/texstudio-org/texstudio) · [LaTeX Workshop](https://github.com/James-Yu/LaTeX-Workshop) · [Tectonic](https://github.com/tectonic-typesetting/tectonic) · [TinyTeX](https://github.com/rstudio/tinytex) · [KaTeX](https://github.com/KaTeX/KaTeX) |
| 图表 | [Mermaid](https://github.com/mermaid-js/mermaid) · [WaveDrom](https://github.com/wavedrom/wavedrom) |
| 格式导入 | [rhwp](https://github.com/edwardkim/rhwp) · [officecrypto-tool](https://github.com/zurmokeeper/officecrypto-tool) · [word-extractor](https://github.com/morungos/node-word-extractor) · [ppt-to-text](https://github.com/JaredYe04/ppt-to-text) |
| Agent | [Codex](https://github.com/openai/codex) · [Cursor](https://cursor.com/) · [Zed](https://github.com/zed-industries/zed) · [Manus](https://manus.im/) · [Model Context Protocol](https://github.com/modelcontextprotocol/typescript-sdk) |
| 界面 | [React](https://github.com/facebook/react) · [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons) · [Lucide](https://github.com/lucide-icons/lucide) |

# 📜 许可证

NeuProse 基于 [Apache License 2.0](LICENSE) 开源。第三方组件的许可证见 [`NOTICE`](NOTICE) 与打包产物中的 `THIRD-PARTY-NOTICES.txt`。

Community: [LINUX DO](https://linux.do/)
