# NeuProse 扩展市场

[繁體中文](#繁體中文) · [English](#english)

在桌面应用中打开「设置 → 扩展市场」，可浏览官方和社区扩展，按 Skill、MCP 或来源筛选。编辑器里的「工具、技能与扩展」也能打开市场。安装后的 Skill 可在「全局 Skills」中启用、停用或删除。安装 MCP 配置后，在「MCP 连接」中配置所需的认证令牌，再点击「连接」。

## 研究扩展

| 扩展 | 用途和启用方式 |
| --- | --- |
| 学术论文转演示文稿 | 安装后在 NeuProse 演示任务中选用。提供论文或已授权的项目资料、汇报场景和时长，即可调用内置学术演示流程，制作带有来源和定时讲稿的可编辑 PPTX。[内置流程](../skills/neuprose-ppt/SKILL.md) |
| Hugging Face 科研检索 | 安装后可直接连接，检索 Hub 上公开的论文、模型卡、数据集卡和文档。匿名连接提供公开只读检索。[官方说明](https://huggingface.co/docs/hub/en/agents-mcp) |
| GitHub（只读） | 在 MCP 连接中填入 GitHub 个人访问令牌再连接。可搜索代码，查看令牌有权读取的仓库文件、议题和拉取请求。[认证与只读模式](https://github.com/github/github-mcp-server/blob/main/docs/remote-server.md) |
| Papers with Code | 无需令牌即可连接。可检索公开论文、查找关联实现和对照基准测试结果。[服务说明](https://huggingface.co/spaces/huggingface/paperswithcode-mcp/blob/main/mcp_server/README.md) |

## 投稿

从市场点击「提交扩展」，或直接打开 [GitHub 投稿表单](https://github.com/jiassia/NeuProse/issues/new?template=marketplace.yml)。也可提交修改 [catalog.json](catalog.json) 的 Pull Request。请附项目来源、许可证和可复现的使用步骤。审核合并后，用户刷新市场即可看到目录更新。

每个条目需要稳定的 `id`、`kind`、`name`、`description`、`publisher`、`version` 和 `homepage`。`version` 表示市场条目的配置版本。社区投稿填写 `official: false`。`id` 可以使用小写字母、数字和短横线，最长 64 位。可选字段 `localizations` 接受 `zh`、`zh-TW` 和 `en`。每个语言项提供 `name` 和 `description`，缺少对应语种时显示条目的默认文字。

- **Skill** 的 `kind` 为 `skill`。社区条目的 `package` 包含 `format`（`markdown` 或 `zip`）、`url` 和 `sha256`。使用指向完整 Git 提交 SHA 的 `raw.githubusercontent.com` 下载地址。Markdown 需要含 `name` 和 `description` 的 `SKILL.md` frontmatter。ZIP 根目录或唯一外层文件夹中应有 `SKILL.md`，压缩包和解压内容各最多 10 MiB，单个文件最多 2 MiB。Windows 可用 `Get-FileHash -Algorithm SHA256` 计算小写校验和。官方条目也可通过 `package.markdown` 提供可离线安装的简短指引。
- **MCP** 的 `kind` 为 `mcp`。`endpoint` 填写公开的 HTTPS Streamable HTTP 地址。`requiresToken` 指明连接前是否需要 Bearer 令牌。市场会安装连接配置。仅提供本机进程的 MCP 可由用户在 MCP 连接页面手动配置。

## 审核与发布

维护者审核版权、发布者关联、资源内容、服务能力和认证范围后，将条目合入主分支。市场从主分支读取目录。网络不可达或线上目录的 `generation` 版本较旧时，市场保留当前目录副本。首次启动使用随应用附带的目录。普通投稿沿用当前目录的 `generation`，目录迁移时由维护者更新该值。

Windows x64 安装包由维护者在本地构建和验证。通过后，将安装程序、增量更新映射和 `latest.yml` 上传到同一个 GitHub Release。仅调整市场目录的投稿无需重新打包应用。

## 繁體中文

在桌面程式的「設定 → 擴充功能市集」安裝項目。在「全域 Skills」管理已安裝的 Skill，在「MCP 連線」連接服務。從市集安裝 MCP 時會先儲存連線設定。

- **學術論文轉簡報**可在 NeuProse 簡報任務中選用。提供論文或已授權的研究資料、報告場合與時間，便可透過內建流程製作包含出處和逐頁講稿時間的可編輯 PPTX。[內建流程](../skills/neuprose-ppt/SKILL.md)
- **Hugging Face 研究資源搜尋**可直接連線，查找公開論文、模型卡、資料集卡和文件。[官方說明](https://huggingface.co/docs/hub/en/agents-mcp)
- **GitHub（唯讀）**使用 GitHub 個人存取權杖連線，搜尋程式碼並查看權杖可讀取的儲存庫、議題和 Pull Request。[驗證與唯讀模式](https://github.com/github/github-mcp-server/blob/main/docs/remote-server.md)
- **Papers with Code**無須權杖即可連線，搜尋公開論文、相關實作和基準測試結果。[服務說明](https://huggingface.co/spaces/huggingface/paperswithcode-mcp/blob/main/mcp_server/README.md)

## English

Install entries from **Settings → Marketplace**. Manage installed skills under **Global Skills**. Marketplace installation saves the connection settings for an MCP server. Open **MCP Connections** to add a token when required and connect.

- **Academic Paper to Slides** launches the built-in workflow in a NeuProse presentation task. Provide a paper or authorized research sources, the audience, and a speaking time to create an editable PPTX with citations and timed speaker notes. [Built-in workflow](../skills/neuprose-ppt/SKILL.md)
- **Hugging Face Research** connects without a token for public discovery of papers, model and dataset cards, and documentation. [Official documentation](https://huggingface.co/docs/hub/en/agents-mcp)
- **GitHub (Read-only)** uses a GitHub personal access token to search code and read the repositories, issues, and pull requests that token can access. [Authentication and read-only mode](https://github.com/github/github-mcp-server/blob/main/docs/remote-server.md)
- **Papers with Code** connects without a token to search public research, find implementations, and compare benchmark results. [Service documentation](https://huggingface.co/spaces/huggingface/paperswithcode-mcp/blob/main/mcp_server/README.md)
