---
name: neuprose-ppt
description: Create editable academic PowerPoint presentations from local research manuscripts, papers, data, and templates and verify the source locations. Use for lab meetings, thesis defenses, conferences, proposals, or grant presentations.
metadata:
  version: 1.4.0
---

# NeuProse academic presentations

Use the `neuprose` CLI or the local NeuProse MCP server. Both work with saved files while the desktop editor is closed. Check `neuprose research --help` or look for `research_slides` and `research_verify` in the MCP tool list. If neither route is available, ask the user to install or update NeuProse.

1. Use the authorized research folder with `--dir`, or repeat `--input` for selected files. Set `--main` only for the manuscript the user designates. Pass the supplied PowerPoint template with `--template`. Choose a new `.pptx` output in an authorized location. Each deck needs an output folder for its own `sources-manifest.md`.
2. Generate the deck using the requested scenario and language. The defaults are `lab-meeting` and `auto`. Source excerpts stay in their original language. Read any warnings reported by generation.
3. Verify the generated deck with the original `source_root` returned by generation. Inspect the PPTX and its adjacent `sources-manifest.md`. Report unavailable objects, missing evidence, and verification failures. Deliver the two saved files together.

```sh
neuprose research slides --dir "./project" --main "draft.docx" --template "lab.pptx" --scenario lab-meeting --lang en --output "./project/findings.pptx" --json
neuprose research verify --deck "./project/findings.pptx" --dir "./project" --json
```

With local MCP, use `research_slides` with `dir` or an array of `inputs`, `output`, and the applicable `main`, `template`, `scenario`, and `lang`. Then call `research_verify` with the saved `deck` path and `source_root` as `dir`.
