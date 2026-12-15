<p align="center">
  <a href="README.md">English</a> · <a href="README.zh-CN.md">简体中文</a> · <strong>繁體中文</strong>
</p>

# NeuProse 1.5 — 開放原始碼 AI 辦公套件

在同一個工作區編輯文件、試算表、簡報、PDF、Markdown 和 LaTeX。你可以請 Agent 整理重點、核對資料或擬定報告，再逐項檢視修改。

[1.5 更新說明](release-notes/v1.5.md) · [命令列指南](packages/cli/README.md)

## 一個工作區，六個編輯器

檔案樹、對話和成果都屬於目前的專案資料夾。桌面 Agent 可以讀取任務範圍內的檔案、提出修改，並將新成果儲存到工作區。可以先檢視建議再套用修改。本機編輯無須模型。執行 AI 任務時，該任務使用的資料可能傳送到你選擇的服務。

| 編輯器     | 主要功能                                                                        |
| ---------- | ------------------------------------------------------------------------------- |
| Word       | 分頁排版、頁首、註腳、註解、追蹤修訂和格式範本。                                |
| Excel      | 公式、篩選、樞紐分析表、原生圖表，可匯入 CSV 和受支援的試算表格式。             |
| PowerPoint | 編輯文字、圖案、圖片、表格、圖表和受支援的 SmartArt，管理佈景主題及投影片母片。 |
| PDF        | 閱讀、搜尋、批註、簽名、填寫表單，在本機轉為受支援的辦公格式。                  |
| Markdown   | 表格、數學公式、Mermaid、註腳，可匯出為 Word 或 HTML。                          |
| LaTeX      | 多檔案專案、大綱、BibTeX、編譯、原始碼與 PDF 雙向定位。                         |

Word、Markdown 和 LaTeX 可透過設定好的模型提供行內補全文字。程式提供繁體中文、簡體中文和英文介面，並支援淺色及深色主題。Agent 支援多家模型服務及自訂的 OpenAI 相容端點。

## 發布與開發

[已發布的安裝程式](https://github.com/jiassia/NeuProse/releases) · [原生建置工作流程](.github/workflows/build-native-artifacts.yml)

macOS 版本採用 ad hoc 簽署，未經 Apple 公證。請從正式發布頁下載 Apple Silicon 安裝套件，對照該次發布附上的 SHA-256 驗證下載檔案，再將 `Neuprose.app` 移到「應用程式」。如果首次啟動時遇到 Gatekeeper 阻擋，先嘗試「系統設定 → 隱私權與安全性 → 強制打開」。[Apple 的 Gatekeeper 說明](https://support.apple.com/zh-tw/102445)

如果這份已驗證的官方副本仍受到下載隔離機制阻擋，可用下列指令遞迴清除這個 App 套件的延伸屬性，再開啟程式。

```sh
xattr -cr /Applications/Neuprose.app
```

安裝 Node.js 22.12 或更新版本和 npm 10 或更新版本，接著從儲存庫根目錄執行下列指令。

```sh
npm install
npm run dev
```

以 `npm run build:all` 建置六個編輯器和桌面 Shell，再執行 `npx electron apps/shell` 啟動。修改主程序或 preload 後需要重新建置。請在對應的作業系統執行 `npm run dist:win`、`npm run dist:mac` 或 `npm run dist:linux` 來打包。提交前請執行 `npm run typecheck`、`npm run lint` 和 `npm run check:theme-colors`。[設計系統](packages/ui/src/DESIGN-SYSTEM.md) · [回報問題](https://github.com/jiassia/NeuProse/issues)

桌面程式版本以 `apps/shell/package.json` 為準。安裝程式、更新資訊清單、CLI 和 Git 標籤使用完整版本號，例如 `1.5.0` 或 `v1.5.0`。程式介面及發布標題顯示 `1.5`，並保留非零修補版本號和預覽版標記。

## 授權與致謝

NeuProse 依 [Apache License 2.0](LICENSE) 授權。第三方授權請見 [NOTICE](NOTICE) 及安裝套件內的 `THIRD-PARTY-NOTICES.txt`。[LINUX DO 社群](https://linux.do/)

感謝 [Univer](https://github.com/dream-num/univer)、[Tiptap](https://github.com/ueberdosis/tiptap)、[CodeMirror](https://github.com/codemirror/dev)、[PDF.js](https://github.com/mozilla/pdf.js)、[EmbedPDF](https://github.com/embedpdf/embed-pdf-viewer)、[Tectonic](https://github.com/tectonic-typesetting/tectonic)、[KaTeX](https://github.com/KaTeX/KaTeX)、[React](https://github.com/facebook/react) 和 [Model Context Protocol](https://github.com/modelcontextprotocol/typescript-sdk) 等專案。
