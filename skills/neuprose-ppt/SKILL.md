---
name: neuprose-ppt
description: Build source-grounded academic PowerPoint decks from local research manuscripts, papers, data, and lab templates using NeuProse.
metadata:
  version: 1.4.0
---

# NeuProse academic presentations

**Choose tools for the task.** Reuse current live facts this turn for the same document, scope and revision. Answer questions such as page count directly when covered. Read only missing or stale details with `office_get_context` or `slides_read`. Load references and `ppt_get_contract` schemas only for the current step. Check `models_capabilities` only when an unknown capability affects the next decision.

For direct edits, batch compatible changes to known IDs in `slides_apply_txn`. Reuse returned IDs. Use authorized Office tools and pinned revisions. Respect approvals and save mode. Only the root may save via `office_save`. Claim a save only with a successful save receipt. Report partial progress and the exact capability gap if blocked.

**Academic Native is the default for research decks.** Use `folder_index_research_sources` when authorized source IDs or roles are missing. Reserve author contributions for the user-designated manuscript. Attribute other findings to their source. Read and bind each slide's exact passage with `ppt_bind_research_excerpt` and use its returned `sourceId` in claims.

Load `references/authoring.md` when extracting research assets. Preserve original Word pictures, tables and OMML. Report gaps for binary .doc. Use `ppt_crop_pdf_region` for original PDF figures and complex tables. Confirm PDF table cells against their original page before binding exported values. Use exact workbook ranges for editable charts. Display caches do not establish workbook values. Keep original figures, equations and data, including captions, units and missing values.

**Plan and sample:** Keep the requested page count and exact claims. Upload `draft_put_json(kind="plan-proposal")` and register with `ppt_register_plan`. Use the first fitting `recommendedStyleDirections` preset for a requested style and show the actual sample before polling on style. Aim for one takeaway per page, a 60-30-10 palette, at least 25% whitespace, at least 40% focal weight and varied adjacent body layouts. Consult `references/visual-design.md` for unresolved layout choices. Never call `ppt_create_draft` without the actual registered `planId`.

- **Route A:** Register the selected `templatePath`. Run `ppt_prepare_native_sample`, one `slides_apply_txn`, then `ppt_review_native_sample`. Keep the template master, background, logo and footer. Fit new objects inside page safe areas, inspect partial geometry and fix major findings before approval. Create the draft, then load `scene` and `references/native-layout.md` before building the full Scene.
- **Route B:** Use only at the user's explicit request for creative covers or conceptual pages when a configured image model can isolate them. Load `references/image-guided.md` at that stage and set `specification.auditMockup=true` for mockup review. Keep all scientific evidence and other pages native.

**Scene:** Place every `sceneBinding.requiredElements` item on its target slide with the exact `elementId` and `elementType`. Omit `draftId` when storing a patch for an uncompiled Scene. Pass `patchResourceId` and, before the first compile, `baseSceneResourceId` to `ppt_measure_layout` and `ppt_patch_scene`. Use the current Scene revision for validation.

**Verify and deliver:** Load `references/qa-repair.md` for QA. Validate, measure, render and inspect every page and required object. Verify source revisions, locators and excerpts, timed notes, and one or two source-backed defense questions with answers per slide. Report missing objects, failed conversions and unverified source jumps. Finalize and save only after verification. Reuse pinned references.
