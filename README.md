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
  <a href="#-实机演示">实机演示</a> ·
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

**主页** · 从「快速开始」进入六个编辑器，或打开本地文件夹，把相关资料放在同一个工作区。

<picture>
  <source media="(prefers-color-scheme: dark)" srcset=".github/readme/home-dark.png" />
  <img src=".github/readme/home-light.png" width="100%" alt="NeuProse 1.5 主页上的文件入口和六个编辑器" />
</picture>

<details>
<summary>展开查看工作区、表格、演示、PDF 和深色主题截图</summary>

**工作区与 Agent** · 左侧按类型筛选文件，右侧查看任务范围、输入要求，或直接选择常用任务。

<img src=".github/readme/workspace-agent.png" width="100%" alt="海岚书店工作区的文件列表与 Agent 侧栏" />

**编辑器与深色主题**

<table>
  <tr>
    <td width="50%" align="center"><img src=".github/readme/sheets.png" alt="上半年销售月报和月度销售额柱状图" /><br /><b>表格</b> · <sub>分类汇总与月度对比</sub></td>
    <td width="50%" align="center"><img src=".github/readme/slides.png" alt="夜读会幻灯片封面和四页缩略图" /><br /><b>演示</b> · <sub>逐页浏览，单独编辑文字与形状</sub></td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src=".github/readme/pdf.png" alt="夏日夜读会手册的第一页与缩略图导航" /><br /><b>PDF</b> · <sub>缩略图导航、全文搜索与批注</sub></td>
    <td width="50%" align="center"><img src=".github/readme/home-dark.png" alt="深色主题" /><br /><b>深色主题</b> · <sub>界面随主题切换，文档内容保持原样</sub></td>
  </tr>
</table>

</details>

# 🎬 实机演示

[Word](#word-翻译并审阅选段) · [表格](#表格-核对销售目标) · [演示](#演示-选中重叠的图形) · [PDF](#pdf-跨页查找关键词) · [Markdown](#markdown-更新筹备清单) · [LaTeX](#latex-在源码中预览公式) · [工作区](#工作区-筛选文件与填写任务)

跟着「海岚书店」筹备一场夏日夜读会。以下动图录自 NeuProse 1.5 Windows 桌面版，使用虚构的示例文件。Word 演示调用了真实模型，剪去了部分等待时间。

## Word 翻译并审阅选段

选中邀请函的开场白，右键选择「插入到对话」，请 Agent 翻译成英文并保留邀请函的语气。看过译文后，让它替换选段。原文标红，译文标绿。点击「同意」采纳译文，标题和活动安排保持原样。

<img src=".github/readme/word-edit.gif" width="100%" alt="把邀请函开场白发给 Agent 翻译，在 Word 中核对红绿修订并采纳译文" />

## 表格 核对销售目标

把 6 月图书销售额从 21,000 改为 34,000，当月合计随公式重算为 50,000。目标完成率从 **82.2%** 升到 **111.1%**，条件格式也从橙色变为绿色。撤销一次，就能恢复原来的数字和颜色。

<img src=".github/readme/sheets-recalc.gif" width="100%" alt="修改 6 月图书销售额，查看合计、目标差额和完成率的变化，再撤销修改" />

## 演示 选中重叠的图形

封面上的太阳、书本和背景相互重叠。打开「图层预览」，逐层找到橙色太阳，点击「选中」后拖到左侧。书本和标题留在原位，撤销即可对比两种构图。

<img src=".github/readme/slide-layers.gif" width="100%" alt="在图层预览中找到橙色太阳，单独移动它，再还原封面构图" />

## PDF 跨页查找关键词

打开活动手册，选择「适应页面」查看整页。搜索「读者」，用搜索框旁的箭头从第 3 页跳到第 4 页，两处匹配的文字都会高亮显示。

<img src=".github/readme/pdf-search.gif" width="100%" alt="在 PDF 手册中搜索读者，依次查看阅读分享与交换书单两页的匹配结果" />

## Markdown 更新筹备清单

在可视化编辑器里勾选「布置露台灯光，检查音响」，再切到源码，补上一行 `- [ ] 准备茶水和备用座椅`。切回后，新任务就有了可勾选的复选框，原来的完成状态也保留着。

<img src=".github/readme/markdown-edit.gif" width="100%" alt="在可视化清单中完成一项任务，切换到 Markdown 源码新增待办，再切回检查" />

## LaTeX 在源码中预览公式

从左侧大纲跳到对应小节，把鼠标悬停在公式源码上，就能检查月均到场人数的求和符号和同比增长率的分式。预览单个公式无需编译全文，生成完整 PDF 需先配置 TeX Live。

<img src=".github/readme/latex-math.gif" width="100%" alt="从 LaTeX 大纲定位小节，悬停查看求和公式和增长率分式的排版" />

## 工作区 筛选文件与填写任务

在同一个文件夹里，按「表格」或「Markdown」筛选文件。找到筹备清单后，点击「检查遗漏」填入任务模板，再补充文件名和要求，例如「本次只看《活动筹备清单.md》，只列出未勾选的事项」。

<img src=".github/readme/workspace-tasks.gif" width="100%" alt="按类型筛选书店工作区的文件，选择检查遗漏模板并在发送前补充任务要求" />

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
