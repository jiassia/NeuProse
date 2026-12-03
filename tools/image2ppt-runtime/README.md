# Image2PPT runtime

This directory carries the self-contained Nature Image2PPT 1.1.0 workflow,
its Windows x64 CPython 3.12.10 interpreter and its Python dependencies. The
application packages it as `resources/image2ppt-runtime`. No user-installed
Image2PPT skill or system Python is needed. The upstream implementation and
the complete worker prompts are in `upstream/`; its MIT license is in
`upstream/LICENSE`. Its manifest identifies upstream commit
`3bcedf41a277a3a4ae8024f6030437930c969d30`.

The embedded interpreter comes from the official Python 3.12.10 Windows x64
embeddable distribution, SHA-256
`4acbed6dd1c744b0376e3b1cf57ce906f9dc9e95e68824584c8099a63025a3c3`.
Its license is in `python/LICENSE.txt`. Exact Python package versions and
wheel hashes are in `requirements.lock.txt`; each installed distribution keeps
its license files and metadata under `python/Lib/site-packages/*.dist-info/`.
The PDFium dependency carries its third-party license texts there as well.

`index.cjs` exports `runtimePaths(root?)`, `buildCommand(operation, args,
root?)` and `makeEnvironment(baseEnv?, root?)`. `buildCommand` returns a
`{file, args}` pair for `spawn` or `execFile` without a shell. Use
`makeEnvironment` for this process and the actual page workers, so the
upstream prompt's plain `python` QA commands resolve to the bundled interpreter.
It adds no state machine and never marks a page as dispatched or recorded on
its own. All state transitions remain with the upstream CLI.

The same interface is available as a command line:

```powershell
node tools/image2ppt-runtime/index.cjs doctor
node tools/image2ppt-runtime/index.cjs prepare <image...> --job-dir <run> --image-backend builtin-imagegen
node tools/image2ppt-runtime/index.cjs next <run> --json
node tools/image2ppt-runtime/index.cjs worker-prompt <run> --page page_001 --out <run>/pages/page_001/worker-prompt.md
node tools/image2ppt-runtime/index.cjs dispatch <run> --page page_001 --agent-id <real-worker-id> --prompt-file <run>/pages/page_001/worker-prompt.md
node tools/image2ppt-runtime/index.cjs record <run> --page page_001 --agent-id <real-worker-id>
node tools/image2ppt-runtime/index.cjs finalize <run>
node tools/image2ppt-runtime/index.cjs final-qa <run>
```

Use absolute paths for the run and prompt file. The prompt builder does not
start a worker. Dispatch only after a real worker is created, and record only
after it returns passing artifacts. The first page or final QA call may report
pending visual review; follow `upstream/SKILL.md` and the QA contract before
reporting completion. PowerPoint COM or LibreOffice remains necessary for
rendered QA. Formula-bearing pages require the engines and converters described
in `upstream/references/runtime-dependencies.md`.

`doctor` checks tool availability, not a successful slide render. With no
configured OCR token, `builtin-ink` provides text geometry only. The upstream
workflow supports configured OCR and image backends; do not put credentials in
this directory, page prompts, manifests, or run artifacts. Set
`IMAGE2PPT_CONFIG_HOME` to the application's private configuration directory
when using persistent settings.

For a clean source checkout without the binary runtime, execute
`prepare-runtime.ps1 -BootstrapPython <path-to-python-with-pip>` on Windows x64.
This downloads the official interpreter and hash-locked PyPI wheels into a
directory inside this project and installs only into `python/`; it does not
modify the bootstrap interpreter or the user's Python installation. Build
inputs are excluded from the packaged resources.
