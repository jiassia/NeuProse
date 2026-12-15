<p align="center">
  <a href="README.md">English</a> · <strong>简体中文</strong> · <a href="README.zh-TW.md">繁體中文</a>
</p>

# NeuProse 1.5 — 开源 AI 办公套件

在一个工作区里编辑文档、表格、演示文稿、PDF、Markdown 和 LaTeX。你可以让 Agent 总结文件、核对数据或起草报告，再逐项审阅修改。

[1.5 更新说明](release-notes/v1.5.md) · [命令行指南](packages/cli/README.md)

## 一个工作区，六个编辑器

真实文件树、会话和成果都属于当前项目文件夹。桌面 Agent 可以读取任务范围内的文件、提出修改、将新成果写入工作区。修改可先审阅再采纳。本地编辑无需模型。运行 AI 任务时，任务所用资料可能发送给你选定的服务商。

| 编辑器     | 主要功能                                                              |
| ---------- | --------------------------------------------------------------------- |
| Word       | 分页排版、页眉、脚注、批注、修订、排版模板。                          |
| Excel      | 公式、筛选、数据透视、原生图表，导入 CSV 和受支持的表格格式。         |
| PowerPoint | 编辑文本、形状、图片、表格、图表和受支持的 SmartArt，管理主题和母版。 |
| PDF        | 阅读、搜索、批注、签名、表单填写，本地转换为受支持的办公格式。        |
| Markdown   | 表格、公式、Mermaid、脚注，导出 Word 或 HTML。                        |
| LaTeX      | 多文件工程、大纲、BibTeX、编译、源码与 PDF 双向定位。                 |

Word、Markdown 和 LaTeX 支持通过已配置的模型提供灰字补全。应用提供简体中文、繁体中文和英文界面，以及浅色和深色主题。Agent 支持多家模型服务商和自定义 OpenAI 兼容端点。

## 发布与开发

[已发布安装包](https://github.com/jiassia/NeuProse/releases) · [原生构建工作流](.github/workflows/build-native-artifacts.yml)

macOS 版本采用 ad hoc 签名，未经 Apple 公证。请从正式发布页下载 Apple Silicon 安装包，对照当次发布附带的 SHA-256 核验下载文件，再将 `Neuprose.app` 拖入「应用程序」。如果首次启动时遇到 Gatekeeper 拦截，先尝试「系统设置 → 隐私与安全性 → 仍要打开」。[Apple 的 Gatekeeper 说明](https://support.apple.com/zh-cn/102445)

如果这份已核验的官方副本仍因下载隔离被拦截，可用以下命令递归清除该应用包的扩展属性，再打开应用。

```sh
xattr -cr /Applications/Neuprose.app
```

安装 Node.js 22.12 或更新版本及 npm 10 或更新版本，然后从仓库根目录执行以下命令。

```sh
npm install
npm run dev
```

通过 `npm run build:all` 构建六个编辑器及桌面 Shell，再运行 `npx electron apps/shell` 启动。修改主进程或 preload 后需要重新构建。安装包需在对应系统运行 `npm run dist:win`、`npm run dist:mac` 或 `npm run dist:linux`。提交前请运行 `npm run typecheck`、`npm run lint` 和 `npm run check:theme-colors`。[设计系统](packages/ui/src/DESIGN-SYSTEM.md) · [反馈问题](https://github.com/jiassia/NeuProse/issues)

桌面产品版本以 `apps/shell/package.json` 为准。安装包、更新清单、CLI 和 Git 标签使用完整版本号，例如 `1.5.0` 或 `v1.5.0`。界面及发布标题显示为 `1.5`，并保留非零补丁号及预发布标记。

## 许可证与致谢

NeuProse 以 [Apache License 2.0](LICENSE) 开源。第三方许可证见 [NOTICE](NOTICE) 和安装包内的 `THIRD-PARTY-NOTICES.txt`。[LINUX DO 社区](https://linux.do/)

感谢 [Univer](https://github.com/dream-num/univer)、[Tiptap](https://github.com/ueberdosis/tiptap)、[CodeMirror](https://github.com/codemirror/dev)、[PDF.js](https://github.com/mozilla/pdf.js)、[EmbedPDF](https://github.com/embedpdf/embed-pdf-viewer)、[Tectonic](https://github.com/tectonic-typesetting/tectonic)、[KaTeX](https://github.com/KaTeX/KaTeX)、[React](https://github.com/facebook/react) 和 [Model Context Protocol](https://github.com/modelcontextprotocol/typescript-sdk) 等项目。
