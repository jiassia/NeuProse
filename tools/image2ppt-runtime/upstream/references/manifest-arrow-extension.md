# Standard Manifest Arrow Extension

These fields extend the local standard `pages/page_NNN/manifest.json`. All manifest fields, source-pixel coordinate rules, inventories, quality checks, and provenance rules remain mandatory.

## Thin connector arrow

```json
{
  "id": "flow-arrow-01",
  "type": "line",
  "points_px": [420, 318, 690, 318],
  "stroke": "#2563EB",
  "stroke_width": 2.2,
  "connector": "straight",
  "start_arrow": "none",
  "end_arrow": "triangle",
  "arrow_width": "med",
  "arrow_length": "med",
  "z_index": 140
}
```

Rules:

- `id` is required and unique within the slide.
- `type` must be `line`; `points_px` follows the source-pixel contract.
- `connector` accepts `straight`, `elbow`, or `curve`.
- `start_arrow` and `end_arrow` accept `none`, `arrow`, `triangle`, `stealth`, `diamond`, or `oval`; at least one must be non-`none`.
- `arrow_width` and `arrow_length` accept `sm`, `med`, or `lg`.
- The postprocessor converts the locally built line into one named `p:cxnSp`; it does not add a second object.
- For measured horizontal-first elbows, optional `route_points_px` stores the complete three-point H-V or four-point H-V-H route as a flat coordinate list. Its first and last points must match `points_px`. Three-point routes use `bentConnector2`; four-point routes use `bentConnector3` with the measured `adj1`. Optional `connector_adjustments` maps preset guide names to integer values for elbows without a measured route. Inspection checks these guides in the native connector.
- The same measured-route contract supports vertical-first V-H and V-H-V elbows. The postprocessor uses one native connector with a 90-degree transform, swaps its extents around the unchanged center, and applies endpoint-direction flips; the inspector checks rotation, flips and measured adjustment. Repeated postprocessing preserves this transform.
- Four-point measured return routes may bend outside the endpoint box. Preserve their signed `adj1` ratio, including values below 0 or above 100000; do not clamp or reroute them. The standard inspector checks the exact measured guide value and the actual rendered review checks the exterior bend.
- A caption outside the connector is an ordinary standard `text_boxes[]` item. Do not use it as the arrowhead.

## Filled arrow with embedded text

```json
{
  "id": "phase-arrow-01",
  "type": "shape",
  "preset": "rightArrow",
  "box_px": [410, 292, 260, 76],
  "fill": "#2563EB",
  "stroke": "none",
  "text": "下一阶段",
  "font": "Microsoft YaHei",
  "font_size": 16,
  "text_color": "#FFFFFF",
  "bold": false,
  "align": "center",
  "valign": "middle",
  "text_margin_pt": 3,
  "z_index": 140
}
```

Supported presets are `rightArrow`, `leftArrow`, `upArrow`, `downArrow`, `leftRightArrow`, `upDownArrow`, `quadArrow`, `leftRightUpArrow`, `bentArrow`, `uturnArrow`, `stripedRightArrow`, `notchedRightArrow`, `chevron`, and `homePlate`.

The local builder creates one AutoShape from `preset`; the postprocessor names it and writes `text` into that same object's `p:txBody`. Include embedded label text in `text_inventory` so exact-text validation covers it. Do not also create a duplicate centered text box.

## Identification

The profile treats a line as an arrow only when at least one start/end arrow field is non-empty, and treats a non-line shape as an arrow only when its `preset` is one of the supported arrow presets. Ordinary lines and ordinary shapes are untouched.

The postprocessor mirrors the local builder's stable `(z_index, original order)` object-id assignment. Therefore the manifest remains independently reproducible at page and final-deck level; no page-local build script or separate plan is allowed.
