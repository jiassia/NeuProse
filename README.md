<p align="center">
  <strong>English</strong> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a>
</p>

# NeuProse 1.5 — Open-Source AI Office Suite

Edit documents, spreadsheets, presentations, PDFs, Markdown, and LaTeX in one place. Ask the Agent to summarize files, compare figures, or draft a report, then review its changes.

[What’s new in 1.5](release-notes/v1.5.md) · [Command-line guide](packages/cli/README.md)

## One workspace, six editors

Each project folder keeps its file tree, conversations, and results together. The desktop Agent can read files in scope, suggest changes, and write new results into the workspace. Review proposed edits before applying them. Local editing does not require a model. When you run an AI task, task data may be sent to the provider you selected.

| Editor | What you can do |
| --- | --- |
| Word | Edit paginated documents with headers, footnotes, comments, tracked changes, and formatting templates. |
| Excel | Work with formulas, filters, pivot tables, and native charts. Import CSV and supported spreadsheet formats. |
| PowerPoint | Edit text, shapes, pictures, tables, charts, and supported SmartArt. Work with themes and slide masters. |
| PDF | Read, search, annotate, sign, fill forms, and convert to supported office formats locally. |
| Markdown | Write with tables, math, Mermaid, and footnotes. Export to Word or HTML. |
| LaTeX | Work on multi-file projects with outlines, BibTeX, compilation, and source-to-PDF navigation. |

Word, Markdown, and LaTeX offer inline completions with a configured model. The app supports English, simplified and traditional Chinese, and light and dark interface themes. The Agent accepts multiple model providers and custom OpenAI-compatible endpoints.

## Releases and development

[Published installers](https://github.com/jiassia/NeuProse/releases) · [Native build workflow](.github/workflows/build-native-artifacts.yml)

The macOS build is ad hoc signed and has no Apple notarization. Download the Apple Silicon installer from the official release and verify its SHA-256 against the checksum published there before copying `Neuprose.app` to Applications. If Gatekeeper blocks the first launch, try **System Settings → Privacy & Security → Open Anyway**. [Apple's Gatekeeper guidance](https://support.apple.com/en-us/102445)

If that verified official copy remains blocked by download quarantine, use the following command on that specific app bundle, then open it again. The command clears the bundle's extended attributes recursively.

```sh
xattr -cr /Applications/Neuprose.app
```

Install Node.js 22.12 or later and npm 10 or later, then run the commands from the repository root.

```sh
npm install
npm run dev
```

Use `npm run build:all` to build all editors and the shell. Run `npx electron apps/shell` to launch the build. Rebuild after changes to main-process or preload code. Installer builds run on their target systems with `npm run dist:win`, `npm run dist:mac`, or `npm run dist:linux`. Run `npm run typecheck`, `npm run lint`, and `npm run check:theme-colors` before sending changes. [Design system](packages/ui/src/DESIGN-SYSTEM.md) · [Report an issue](https://github.com/jiassia/NeuProse/issues)

The desktop product version comes from `apps/shell/package.json`. Installers, update manifests, the CLI, and Git tags use the full version, such as `1.5.0` or `v1.5.0`. The app and release titles show `1.5` and retain significant patch numbers and prerelease identifiers.

## License and credits

NeuProse is released under the [Apache License 2.0](LICENSE). See [NOTICE](NOTICE) and the bundled `THIRD-PARTY-NOTICES.txt` for third-party licenses. [LINUX DO community](https://linux.do/)

NeuProse draws on projects including [Univer](https://github.com/dream-num/univer), [Tiptap](https://github.com/ueberdosis/tiptap), [CodeMirror](https://github.com/codemirror/dev), [PDF.js](https://github.com/mozilla/pdf.js), [EmbedPDF](https://github.com/embedpdf/embed-pdf-viewer), [Tectonic](https://github.com/tectonic-typesetting/tectonic), [KaTeX](https://github.com/KaTeX/KaTeX), [React](https://github.com/facebook/react), and the [Model Context Protocol](https://github.com/modelcontextprotocol/typescript-sdk).
