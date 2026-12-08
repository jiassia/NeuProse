<p align="center">
  <img src=".github/readme/banner.jpg" width="100%" alt="NeuProse：AI 原生驱动的开源办公套件" />
</p>

<p align="center">
  <a href=".github/readme/neuprose-promo.mp4">
    <img src=".github/readme/promo.webp" width="100%" alt="NeuProse 宣传片" />
  </a>
  <br />
  <sub>▲ 宣传片预览 · <a href=".github/readme/neuprose-promo.mp4">观看完整版（2 分 15 秒，含原创配乐）</a></sub>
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
  <sub>Windows 10 / 11（x64） · 22 种界面语言 · 浅色 / 深色主题 · Apache-2.0 开源</sub>
</p>

---

NeuProse 从底层就为 AI 设计：Agent 不是挂在侧边的聊天框，而是直接读写你的文件。打开一个文件夹，Agent 就能在里面查找资料、读取 Word / PDF / 表格、起草新文档，并把每一处修改交给你审阅；接入知乎后，还能围绕一个知乎问题检索来源、审阅原稿、生成答稿。所有文件保存为原生的 `.docx` `.xlsx` `.pptx`，在 Office 中照常打开。

<table>
  <tr>
    <td width="33%" valign="top"><b>🤖 AI 原生</b><br /><sub>Agent 直接读目录、读文件、改文档，每一步都记录在对话里，修改逐项可审阅、可撤销。</sub></td>
    <td width="33%" valign="top"><b>📁 文件夹即工作区</b><br /><sub>会话、任务和成果都归属一个文件夹，切换文件、关闭标签，对话照常继续。</sub></td>
    <td width="33%" valign="top"><b>💾 原生格式</b><br /><sub>保存时只重写改过的部分，其余逐字节保留，原文件的格式与对象不受影响。</sub></td>
  </tr>
  <tr>
    <td width="33%" valign="top"><b>✍️ 灰字补全</b><br /><sub>Word、Markdown、LaTeX 中边写边出现续写建议，<code>Tab</code> 采纳。</sub></td>
    <td width="33%" valign="top"><b>🔎 知乎写作</b><br /><sub>知乎账号一键登录；搜索知乎问题、整理来源、逐段审阅原稿，一键生成带引用的答稿。</sub></td>
    <td width="33%" valign="top"><b>🔓 完全开源</b><br /><sub>Apache-2.0 协议，支持 30 多家模型服务商与任意 OpenAI 兼容地址。</sub></td>
  </tr>
</table>

# 🌠 截图

**主页：选择文件夹，在中央输入框直接发起任务**

<img src=".github/readme/home-light.png" width="100%" alt="NeuProse 主页" />

**工作区与 Agent：左侧是真实的文件树，右侧是这个文件夹的 Agent 会话**

<img src=".github/readme/workspace-agent.png" width="100%" alt="工作区与 Agent" />

**六个编辑器**

<table>
  <tr>
    <td width="50%" align="center"><img src=".github/readme/word.png" alt="文档" /><br /><b>文档</b> · <sub>分页排版、灰字补全、Agent 停靠</sub></td>
    <td width="50%" align="center"><img src=".github/readme/sheets.png" alt="表格" /><br /><b>表格</b> · <sub>数字格式、汇总行、原生图表</sub></td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src=".github/readme/slides.png" alt="演示" /><br /><b>演示</b> · <sub>高保真渲染、元素级编辑</sub></td>
    <td width="50%" align="center"><img src=".github/readme/pdf.png" alt="PDF" /><br /><b>PDF</b> · <sub>缩略图导航、批注、格式转换</sub></td>
  </tr>
  <tr>
    <td width="50%" align="center"><img src=".github/readme/markdown.png" alt="Markdown" /><br /><b>Markdown</b> · <sub>可视、源码、并排三种模式</sub></td>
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

## 知乎写作

- 👤 **知乎账号登录**：点击主页右上角「知乎登录」，在浏览器中用知乎账号授权即可登录。点击头像打开个人主页，查看资料、关注的人与创作，支持加载更多。登录凭证由系统加密保存在本机。
- 🔑 在「设置 → 外部知识服务」中填写[知乎开放平台](https://developer.zhihu.com/profile)的 Access Secret，打开「启用知乎」。密钥由系统加密保存，可查看连接状态和各接口的今日额度。
- 📝 在文档或 Markdown 中点击状态栏的「知乎写作」，右侧打开写作面板，按「查找相关问题 → 目标问题 → 来源与依据 → 审阅原稿 → 保存答稿」完成一篇回答。
- 🔍 **查找相关问题**：从原稿中提取关键词搜索知乎，为每条结果标出原稿中最相关的段落和还没覆盖的主题。
- 📚 **来源与依据**：搜索结果、精选评论、本人历史作品下的评论都可以加为来源，也可以手工添加摘录或加入本地材料。
- ✍️ **审阅原稿**：「审阅重点缺口」找出与问题最相关的论断段落，由写作模型逐段给出修改理由和修改后的段落，接受后直接替换原文。模型新增的数字和第一人称经历会被拦下，留给作者核实。
- 💾 **保存答稿**：生成带引用标号、来源对照表、待核实清单和问题链接的答稿，保存为 `.docx` 或 `.md`。
- 🤖 Agent 也能搜索知乎内容、读取问题回答、推荐相关问题、全网搜索和查看热榜，每次查询前都会请你确认。
- 🔒 发给知乎的只有关键词和问题链接，原稿段落只发给你配置的写作模型。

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

   正式版在 Windows 本地构建。安装包验证通过后，将 `.exe`、`.exe.blockmap` 和 `latest.yml` 一并上传到对应的 GitHub Release。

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
