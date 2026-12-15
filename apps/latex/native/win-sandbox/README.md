# Windows LaTeX isolation helper

Build with `build.ps1`. The resulting `out/NeuProseLatexSandbox.exe` requires Windows x64 and runs pinned XeLaTeX and xdvipdfmx in successive AppContainer processes. When LaTeX reports changed cross-references, the helper runs up to three XeLaTeX passes in the same private build directory and under the same total timeout, then converts the final XDV. The broker must verify and provision the complete trusted toolchain snapshot, including DLLs, configuration, formats, fonts and package files. The executable digests passed to the helper do not authenticate the rest of that snapshot.

The caller supplies a fresh private build directory and a separately provisioned toolchain under an application-owned root:

```text
<root>/.neuprose-latex-sandbox     UTF-8: NeuProse LaTeX sandbox root v1
<root>/builds/<build-id>/         source snapshot and build output
<root>/toolchains/<version>/      trusted toolchain snapshot
```

Invoke with argument vectors, never a shell command string:

```text
NeuProseLatexSandbox.exe
  --sandbox-root <root> --work-dir <build-dir> --toolchain-dir <toolchain-dir>
  --engine <toolchain-dir>/bin/windows/xelatex.exe
  --engine-sha256 <64 hex characters> --converter-sha256 <64 hex characters>
  --entry <relative .tex or .ltx path> --timeout-ms <1000..300000> --memory-mb <128..4096>
```

The converter path is fixed at `bin/windows/xdvipdfmx.exe`. The helper fixes the engine and converter arguments and creates `neuprose-output.pdf`, `neuprose-output.xdv`, `neuprose-output.log`, `neuprose-output.fls` and `neuprose-output.synctex.gz` in the build directory. Before launching XeLaTeX, the helper writes a `NEUPROSE_SYNCTEX <work-drive> <Windows-ACP>` line to standard error. The broker uses this mapping and code page to interpret only source names in the same authorized build. It must validate captured artifacts and discard output after cancellation or failure.

NeuProse 构建服务现在在读取已验证的构建产物时解析 SyncTeX，在该构建的授权文件范围内直接查索引；点击同步不会再启动原生 helper。下面的原生查询参数仅保留给诊断及旧调用方。

For legacy SyncTeX position queries, create a separate private directory with the validated `neuprose-synctex.exe`, the build's `neuprose-output.synctex.gz` and a zero-byte `neuprose-output.pdf` placeholder. Supply `--sandbox-root`, `--work-dir`, `--timeout-ms` and `--memory-mb` with `--query view` or `--query edit`, `--query-sha256 <64 hex characters>` and `--query-value <location>`. The location for `view` is `line:column:source` with the original indexed source spelling. For `edit` it is `page:x:y` in unrotated, top-left-relative PDF points. The query AppContainer has its own mapped directory and zero capabilities. It runs independently of compilation and the broker validates the returned locations against the original source map.

On cancellation, the broker creates `<build-dir>/.neuprose-cancel` and waits for the helper to exit so that it can terminate and reap the Job, release its drive mappings and remove the build's AppContainer ACL and profile. A hard kill is a last resort and can leave profile or ACL residue. Parent-process exit is monitored. Work and toolchain trees must contain no reparse points or hard links. The helper temporarily maps the current build and the toolchain to two separate local drive letters; their recoverable lease files remain in the application-owned sandbox root. It never changes ACLs on the original TeX Live installation.

The first build of a toolchain snapshot verifies its tree and rejects protected or explicit descendant ACLs, then grants a snapshot-specific capability read-only access and records a seal outside the snapshot. Later builds verify the root file identity, root ACL, seal and two executable digests and reuse that authorization; each build still has a different AppContainer SID and only its own writable work directory. The child token is checked to contain exactly the expected non-network capability. Windows system fonts and the snapshot fonts can be read; font caches remain inside the build.

The broker must publish a new toolchain directory for every version and never modify a published snapshot. The seal does not detect a host process running as the same Windows user that deliberately changes a nested file or child ACL after preparation. It provides no claim of protection against such a host process; changes made by isolated document builds are denied by the capability ACL.

Exit status `0` means the requested process phases and cleanup completed. The broker still requires a complete SyncTeX result block before using a match. Tool exits 1–119 are returned within that range. Statuses 120–127 mean invalid request, isolation setup or execution failure, timeout, parent exit, token verification failure, internal/cleanup failure, storage monitor limit, and cancellation, respectively. Standard output and standard error are forwarded to the caller. Failure to create the AppContainer or assign the Job never falls back to a normal child process.

设置 `NEUPROSE_LATEX_TIMINGS=1` 后，构建服务会让宿主 helper 在标准错误记录 `setup_ms`、`engine_ms`、`converter_ms` 和 `cleanup_ms`；`-1` 表示未到达该执行阶段。该开关不会传给隔离子进程，也不改变校验、限制或清理流程。

The Job has one active process, memory, CPU-time and wall-time limits and kill-on-close. The 512 MiB / 20,000-entry working-tree monitor is sampled and is **not** a hard disk quota. A filesystem with a real storage quota is required before claiming a hard total-storage boundary. Toolchain traversal and ACL propagation can be slow; the broker's deadline must include setup and cleanup, as well as the engine's own timeout.

`canary/Run-Canary.ps1` checks synthetic scoped read/write, private file denial, read-only toolchain, loopback denial, child-process denial, explicit environment and the two-stage argument vector. `canary/Run-Reuse.ps1` tests capability reuse, separate identities, cross-build denial and failed seal/ACL checks. `canary/Run-LongPath.ps1` exercises work and toolchain paths longer than 260 characters. `canary/Run-Lifecycle.ps1` checks cancellation, timeout, launcher exit, child termination, drive release and temporary ACL cleanup. The scripts create only synthetic test files under `out/`; Windows may require permission to create a temporary AppContainer profile. Run them on the installed target and repeat the acceptance matrix for the signed, packaged build.
