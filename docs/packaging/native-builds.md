# NeuProse macOS 和 Linux 构建

本流程仅在 GitHub Actions 手动生成候选安装包，不创建 Release、标签或更新推送，不改动现有 Windows 流程。

1. 工作流进入默认分支后，打开 **Actions → Build NeuProse macOS and Linux installers → Run workflow**。从默认分支运行，输入已审核且可从默认分支追溯的 40 位小写 Git 提交 SHA。命令行等价操作：`gh workflow run build-native-artifacts.yml -f source_sha=<commit-sha>`。
2. 等同一运行的三个原生任务全部成功。运行摘要记录提交、产品版本、预期标签和签名模式。产品版本以 `tools/product-version.mjs` 为准，不需要手填。Node 与各目标所用 Rust 版本锁定；仓库锁文件不能被构建改写。托管镜像的系统 SDK 仍可能更新，重新构建不替代保留原包。
3. 下载这一运行的 **Artifacts**，逐包核对 `SHA256SUMS.txt`（Linux：`sha256sum -c SHA256SUMS.txt`；macOS：`shasum -a 256 -c SHA256SUMS.txt`）。公开仓库的 Actions 附件不是私有存储，不能用来保存私有素材。

| 目标 | 候选文件 |
| --- | --- |
| macOS Apple 芯片、Intel | 每个架构分别生成 `.dmg`、`.zip` |
| Linux x64 | `.AppImage`、`.deb`、`.rpm` |

上传前逐份挂载或解包 DMG、ZIP、AppImage、DEB、RPM（不安装），核对嵌入版本、CPU 架构、运行时及编辑器资源，阻断明显私件、项目测试物和常见密钥特征。不上传测试或构建目录，只保留上表文件和每个目标的校验清单。扫描不能代替来源审查；在公开仓库只构建已审核的公开源码，运行不注入任何私密配置。macOS 包使用 ad-hoc 签名，不使用 Developer ID，也未公证；为此构建在 runner 的临时权限文件里放宽 library validation，不修改正式配置，不能当作正式签名策略。Linux 不签名。三个目标均不交付自动更新元数据。

后续发版时，先在目标平台实际验证打开/安装/典型功能，再人工决定是否批准发布这些原样字节。目标标签必须指向同一构建提交。不要上传 Actions 外层归档、调试文件、测试数据或本地配置；上传后核对每个文件大小和 SHA-256。若发行要求签名或公证，这批候选不能作为替代。

设计参考：[MarkText 原生矩阵](https://github.com/marktext/marktext/blob/develop/.github/workflows/release.yml)、[draw.io 手动附件构建](https://github.com/jgraph/drawio-desktop/blob/dev/.github/workflows/personal-build.yml)、[electron-builder v26 显式关闭发布](https://www.electron.build/v26/docs/publish/)。
