---
name: neuprose-ppt
description: Author, rebuild, and verify editable PowerPoint decks in Neuprose (native Route A or image-guided Route B).
metadata:
  version: 1.2.2
---

# Neuprose editable PPT

**Start a new deck in one parallel turn:** `skills_load({"skillId":"builtin:neuprose-ppt"})` (once), `office_get_context({})`, `models_capabilities({})`, `ppt_get_contract({"kind":"plan-proposal"})`. Do not preload references or other schemas. For current-native edits use `slides_read`/`slides_apply_txn` + `office_save({})` (no `ppt_*`). Always use authorized Office tools and pinned sources/revisions, never file overwrites, external scripts, or substitute APIs; if blocked, report partial progress and the missing capability.

**Plan, then show:** Read only missing excerpts; keep requested page count and exact claims/units/labels; `draft_put_json(kind="plan-proposal")` -> `ppt_register_plan`. Use the first fitting `recommendedStyleDirections` preset when the prompt specifies a theme/style or sample; no blind text style poll before preview. Target one takeaway, 60-30-10 palette, >=25% whitespace, >=40% focal weight, crisp copy, and varied adjacent body `layoutVariant`s. Never call `ppt_create_draft` without the actual registered `planId` (no `tbd`/fabricated IDs).

- **Route B:** Immediately generate 1-2 representative mockups in parallel (`image_generate`, `purpose="mockup"`, `specification.auditMockup=true`, auto-audited via `image_describe`); fix failed audits. For 3+ pages, `ppt_show_image_preview(stage="style-sample")` -> `ppt_review_image_preview`. Once approved, generate remaining pages in one parallel turn (`auditMockup=true` + `styleAnchorResourceIds` in `specification.referenceImageResourceIds`), then show/review the full deck in plan order (for 1-2 pages review full preview directly). **Never load `scene`, `native-layout.md` or `qa-repair.md` before preview approval.** After approval follow the returned reconstruction route: for standard multi-page decks, default to `image2ppt_control` `assign` with one distinct whole-page specialist per page, in parallel waves of up to 4, and wake bound workers concurrently. Never split simple covers, KPI slides, or comparison tables into `collaborate` parts. Reserve `collaborate` for a single page with both a complex foreground illustration and more than 15 complex layers. Use editable objects, not full-slide bitmaps.
- **Route A:** `ppt_prepare_native_sample` -> single batch `slides_apply_txn` (background, focal geometry/card/rule, title + text with explicit contrast) -> `ppt_review_native_sample` (no one-box-per-turn calls). Fix major findings before approval. Then `ppt_create_draft(planId)`; load `scene` and `references/native-layout.md` only before full Scene authoring. Keep sample hierarchy across varied page layouts.

**Route A Scene rules:**
1. **Exact required IDs/types:** Put every `ppt_register_plan.sceneBinding.requiredElements` item in its target `Scene.slides[].elements` using exact `id=elementId` (`fact:...`) and `type=elementType`; never invent substitutes.
2. **Omit `draftId`** when storing `draft_put_json({ kind: "scene-patch", content })` for an uncompiled Scene.
3. **Measure, then patch:** Pass `patchResourceId` (and original `baseSceneResourceId` before first compile) to `ppt_measure_layout` + `ppt_patch_scene`; never rerun `ppt_validate_scene` on the stale old `sceneResourceId`.

**Verify & deliver:** Load `references/qa-repair.md` at QA/repair. Validate, measure, render, inspect every page/required object/note, then publish, finalize, and save. Report exact gaps if blocked. Refs (`authoring.md`, `visual-design.md`, `image-guided.md`) are JIT only; never reload pinned docs.
