# NeuProse 扩展市场

在桌面应用中打开「设置 → 扩展市场」，可浏览官方和社区扩展，按 Skill、MCP 或来源筛选。编辑器里的「工具、技能与扩展」也能打开市场。安装后的 Skill 可在「全局 Skills」中启用、停用或删除。安装 MCP 配置后，在「MCP 连接」中配置所需的认证令牌，再点击「连接」。

## 投稿

从市场点击「提交扩展」，或直接打开 [GitHub 投稿表单](https://github.com/jiassia/NeuProse/issues/new?template=marketplace.yml)。也可提交修改 [catalog.json](catalog.json) 的 Pull Request。请附项目来源、许可证和可复现的使用步骤。审核合并后，用户刷新市场即可看到目录更新。

每个条目需要稳定的 `id`、`kind`、`name`、`description`、`publisher`、`version` 和 `homepage`。社区投稿填写 `official: false`。`id` 可以使用小写字母、数字和短横线，最长 64 位。

- **Skill** 的 `kind` 为 `skill`。`package` 包含 `format`（`markdown` 或 `zip`）、`url` 和 `sha256`。使用指向完整 Git 提交 SHA 的 `raw.githubusercontent.com` 下载地址。Markdown 需要含 `name` 和 `description` 的 `SKILL.md` frontmatter。ZIP 根目录或唯一外层文件夹中应有 `SKILL.md`，压缩包和解压内容各最多 10 MiB，单个文件最多 2 MiB。Windows 可用 `Get-FileHash -Algorithm SHA256` 计算校验和，并将结果转为小写。
- **MCP** 的 `kind` 为 `mcp`。`endpoint` 填写公开的 HTTPS Streamable HTTP 地址。`requiresToken` 指明连接前是否需要 Bearer 令牌。市场会安装连接配置。仅提供本机进程的 MCP 可由用户在 MCP 连接页面手动配置。

## 审核与发布

维护者审核版权、发布者关联、资源内容、服务能力和认证范围后，将条目合入主分支。市场从主分支读取目录，网络不可达时使用当前会话最近一次成功获取的目录，首次启动则使用随应用附带的目录。

合入包含 `apps/shell/package.json` 版本更新的主分支提交会触发 GitHub Actions。工作流构建 Windows x64 EXE、macOS Apple Silicon 和 Intel 的 DMG 与 ZIP，以及 Linux x64 AppImage、DEB 和 RPM，再将安装包和自动更新元数据发布到同一个 GitHub Release。仅调整市场目录的投稿无需重新打包应用。
