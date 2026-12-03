# Neuprose design system

One set of rules for every chrome surface in `packages/ui`, `apps/shell` and the five editor
apps. It is derived from Apple's Human Interface Guidelines (the `apple-design` skill and its
`references/hig/*.md` pages: layout, typography, color, materials, motion, menus, context-menus,
popovers, sheets, toolbars, buttons, settings, designing-for-macos) and is expressed only through
the tokens in `packages/ui/src/tokens.css`.

The rules below are enforced by two checks that live with the overhaul tests:

- `node 测试/overhaul/ui-audit/static-scan.mjs --check` (source): no literal radius, shadow,
  duration, cubic-bezier or font size in chrome CSS and inline styles, no emoji glyphs in TSX,
  no `outline: none` without a `:focus-visible` replacement.
- `node 测试/overhaul/ui-audit/runtime-audit.cjs` (real window, light and dark): no square
  painted chrome, no radius outside the scale, no UI text under 12px, no transition duration
  outside the motion scale, a visible keyboard focus style on every focusable control.

## 1. Chrome versus document content

Chrome is everything the app draws around the document: ribbon, toolbars, menus, dialogs,
panels, the AI panel, the home screen and settings. Document content is what the user authors
or views: document pages, sheet cells, slide content, PDF bitmaps, print and export CSS, chart
palettes, highlight maps, stamps and WordArt presets.

- Chrome uses tokens only.
- Document content keeps its own literal values and is never re-themed (CLAUDE.md rule 4).
  Mark such declarations with a trailing `/* doc-content */` comment, a block with
  `/* doc-content:start */ … /* doc-content:end */`, a whole file with `/* doc-content-file */`
  in its first lines, or a DOM subtree with the `data-doc-content` attribute.
- Liquid Glass and blur belong to floating chrome only (ribbon, toolbars, popovers). Never blur
  content (`materials.md › Don't use Liquid Glass in the content layer`).

## 2. Corner radius by role

Corners are concentric: an inner shape's radius is never larger than its container's. Pick the
radius by role, not by eye.

| Role | Token | Value |
| --- | --- | --- |
| Controls under 26px tall: icon buttons, ribbon small buttons, checkboxes, swatches, tiny chips | `--as-radius-compact` | 7px |
| Icon buttons, ribbon buttons, menu items, list rows, segmented items, chips, text fields, selects, push buttons | `--as-radius-field` | 10px |
| Larger rows and tiles (gallery items, thumbnails, list cards) | `--as-radius-row` | 12px |
| Menus, dropdowns, popovers, context menus, screentips, toasts | `--as-radius-smallCard` | 16px |
| Cards, panels, side panes | `--as-radius-card` | 20px |
| Inspectors, large side panes | `--as-radius-inspector` | 24px |
| AI panel shell | `--as-radius-agent` | 28px |
| Dialogs, sheets, settings window panes | `--as-radius-dialog` | 28px |
| Hero surfaces (home hero, onboarding) | `--as-radius-hero` | 32px |
| Pills, badges, toggles, progress tracks, capsule buttons | `--as-radius-capsule` | 999px |
| Avatars, dots, round icon buttons | `50%` | circle |

Square corners (radius 0) are allowed only for document content and for regions attached to a
window edge or filling their container (title bars, full-width bars, fill layers). A painted box
whose corners float inside its container is always rounded.

Menus and popovers use `--as-radius-smallCard` with `6px` inner padding (`--as-space-xs` +
`--as-space-micro`), so items with `--as-radius-field` keep concentric corners.

## 3. Spacing

Spacing comes from the 4px grid: `--as-space-xs` 4, `--as-space-sm` 8, `--as-space-md` 12,
`--as-space-lg` 16, `--as-space-xl` 20, `--as-space-xxl` 24, `--as-space-section` 32 and up.
`--as-space-micro` (2px) and `--as-space-hairline` (1px) are for optical adjustment only.

## 4. Typography

One UI family (`--as-font-ui`), one mono family (`--as-font-mono`). Sizes come only from the
`--as-text-*` scale (or the legacy `--text-*` aliases that map onto it). The UI minimum is 12px
(`typography.md › Use font sizes that most people can read easily`; desktop minimum 10pt, raised
here for CJK legibility).

| Role | Token | Value |
| --- | --- | --- |
| Captions, badges, status text, shortcut hints | `--as-text-caption` / `--as-text-micro` | 12px |
| Dense lists, secondary labels | `--as-text-compact` | 13px |
| Controls, menu items, tabs, buttons | `--as-text-control` / `--as-text-tab` | 13.5px |
| Body text in panels and dialogs | `--as-text-body` | 14.5px |
| Section headings in panes and dialogs | `--as-text-section` | 15.5px |
| Dialog and pane titles | `--as-text-title` | 21px |
| Hero titles | `--as-text-hero` | 28px |

Weight carries hierarchy (regular, medium 500, semibold 600); avoid light weights.

## 5. Color

Chrome colors come only from the semantic tokens in `tokens.css`. Raw hex or rgb values appear
only on custom-property definition lines. Every new color or shadow token is added to all three
theme blocks (`:root`, `[data-theme='dark']`, the `prefers-color-scheme: dark` fallback).
Per-app accents stay in each app's `styles.css`. One color means one thing: `--as-action` for the
primary action and selection, `--as-error`/`--as-success`/`--as-warning` for status.

## 6. Elevation

| Tier | Token | Use |
| --- | --- | --- |
| Flat | none | rows, buttons, inline content |
| Island | `--as-shadow-island` | ribbon islands, segmented thumbs, small raised controls |
| Card | `--as-shadow-card` | cards, side panes, inspectors |
| Popover | `--as-shadow-popover` | menus, dropdowns, popovers, context menus, screentips, toasts |
| Dialog | `--as-shadow-dialog` | dialogs, sheets, settings window |

Focus rings are not elevation: they use `--as-focus-ring` / `--as-focus-ring-strong`.

## 7. Motion

Motion is brief, purposeful and cancellable (`motion.md › Aim for brevity and precision`).

| Moment | Duration | Easing |
| --- | --- | --- |
| Enter (popover, menu, dialog, sheet, panel) | `--as-motion-medium` 220ms | `--as-spring-ease` |
| Sheet / large panel enter | `--as-motion-sheet` 280ms | `--as-spring-sheet` |
| Exit | `--as-motion-exit` 160ms | `--as-ease-exit` |
| Micro feedback (hover, press, toggle, color) | `--as-motion-fast` 140ms | `--as-spring-press` or `--as-ease-exit` |
| List item insert stagger | `--as-stagger-step` 40ms per item | — |

The only allowed transition durations are 60 (reduced motion), 140, 160, 220 and 280ms.
Popover, menu and dialog enter/exit share one keyframe set (`as-pop-in` / `as-pop-out`:
`scale(0.98) → 1` plus opacity, `transform-origin` at the anchor) defined in `v2-surface.css`.
Looping indicators (spinners, shimmer, pulse) are exempt from the duration scale but still use
token easing. Under `prefers-reduced-motion: reduce` every transition and animation collapses
to an opacity change of at most 60ms.

## 8. Icons

Chrome icons come only from `V2Icon` (`packages/ui/src/v2-sprite.tsx`). No emoji or pictograph
glyphs (⚠️ ℹ️ ✓ 📊 …) in chrome; glyphs that are document content (symbol pickers, bullet
presets) are marked `doc-content`. Icons in one menu group are all present or all absent
(`menus.md › Apply a uniform visual treatment`).

## 9. Interaction states

Every interactive element has five states:

- rest;
- hover: `--as-ribbon-btn-hover` / `--hover` background;
- pressed: `--as-ribbon-btn-active` / `--pressed`, optionally `scale(0.97)` with `--as-spring-press`
  (`buttons.md › Always include a press state for a custom button`);
- focus-visible: `box-shadow: 0 0 0 3px var(--as-focus-ring)` or `outline: 2px solid var(--as-focus)`
  with `outline-offset: 2px`. Never remove an outline without this replacement;
- disabled: `opacity: 0.4`, `cursor: default`, no hover response.

## 10. Component geometry

- Menus, dropdowns, context menus: container `--as-radius-smallCard`, 6px padding,
  `--as-shadow-popover`, popover glass; items `--as-radius-field`, min height 28px,
  `--as-text-control`; separators 1px `--as-separator` with 4px vertical margin; submenus one level
  deep (`context-menus.md › keep them to one level`); an ellipsis on items that open a dialog.
- Dialogs and sheets: `--as-radius-dialog`, `--as-shadow-dialog`, title `--as-text-title`,
  24px padding, footer buttons right-aligned with the primary action last.
- Settings window: fixed sidebar of panes, grouped inset sections with `--as-radius-card`, rows
  at least 44px tall with the control trailing (`settings.md`).
- Text fields, selects, push buttons: height `--as-input-height` (40px) in dialogs, 28-32px in
  dense chrome; radius `--as-radius-field`.
- Ribbon and toolbars: one glass surface, transparent groups, buttons `--as-radius-field`
  (small buttons `--as-radius-compact`), monochrome icons (`toolbars.md › Reduce the use of
  toolbar backgrounds and tinted controls`).

## 11. Shared primitives in `@neuprose/ui`

Every app loads `@neuprose/ui/tokens.css` and `@neuprose/ui/v2-surface.css` at startup and
imports shared React primitives from `@neuprose/ui`. Prefer these components and classes over
per-module duplicates.

### Menus, context menus, and anchored dropdowns

- **React components**:
  - `ContextMenu`: client-coordinate `(x, y)` context menu with automatic `>= 8px` viewport
    boundary clamping (`clampMenuPosition`), thin internal scrollbars when taller than the window,
    outside-press / window-blur / shell-tab dismissal, optional `keepFocus`, and one-level flyout
    submenus.
  - `MenuPopover`: trigger-anchored action menu (`anchorEl` or `anchorRect`) using
    `clampAnchorMenuPosition` and `installPopoverDismiss`.
  - `MenuSurface`: inner `role="menu"` list supporting uniform per-group check and icon slots,
    `checked?: boolean` rendered via `<V2Icon name="check" size={14} />`, right-aligned shortcut
    hints, and one-level submenus indicated via `<V2Icon name="chevron-right" size={12} />` (opened
    on hover or `ArrowRight`, closed on `ArrowLeft` or `Escape`).
  - `Dropdown`: framed select replacement (`.gs-dd*` in `dropdown.css`) with popover glass, 28px
    options, optional filter input, `showCheck`, leading icons, and viewport boundary clamping.
- **CSS classes (`v2-surface.css`)**:
  - `.as-v2-menu`, `.as-v2-context-menu`, `.as-v2-menu--fixed`, `.as-v2-submenu`
  - `.as-v2-menu-item` (modifiers: `.is-active`, `.is-open`, `.is-danger` / `.danger`),
    `.as-v2-menu-check`, `.as-v2-menu-icon`, `.as-v2-menu-label`,
    `.as-v2-menu-shortcut` / `.as-v2-menu-hint`, `.as-v2-menu-submenu-arrow`,
    `.as-v2-menu-sep`, `.as-v2-menu-header`, `.as-v2-menu-custom`.

### Dialogs, sheets, and confirmation alerts

- **React components**:
  - `ModalDialog`: `role="dialog"` / `role="alertdialog"` card inside `.as-v2-backdrop` with
    automatic `useModalKeys` Tab focus trapping, `Escape` dismissal, focus restoration, size
    presets (`sm` 380px, `md` 480px, `lg` 640px, `xl` 840px, `auto`), `flush` mode for multi-pane
    dialogs, and right-aligned footer slots.
  - `ConfirmDialog`: confirmation alert with leading Cancel and trailing primary or `.is-danger`
    destructive action button (`alerts.md › Buttons`).
- **CSS classes (`v2-surface.css`)**:
  - `.as-v2-backdrop` (`.is-closing`), `.as-v2-modal` (`--sm`, `--md`, `--lg`, `--xl`, `--auto`,
    `--flush`, `.is-closing`)
  - `.as-v2-modal-header`, `.as-v2-modal-heading`, `.as-v2-modal-title` (21px / 600),
    `.as-v2-modal-desc` / `.as-v2-modal-subtitle` (14.5px), `.as-v2-modal-close`,
    `.as-v2-modal-body`, `.as-v2-modal-section-title`, `.as-v2-modal-footer`,
    `.as-v2-modal-footer-leading`
  - Buttons and fields: `.as-v2-btn` (`.is-primary` / `.as-v2-btn-primary`, `.is-danger` /
    `.as-v2-btn-danger`, `.is-danger-subtle`, `.is-ghost`, `--sm`, `--capsule`), `.as-v2-field`,
    `.as-v2-field-label`, `.as-v2-input` (`--compact`).

### Inset settings groups and toggle controls

- **React components**:
  - `InsetSection`, `InsetGroup`, `InsetRow`: grouped `--as-radius-card` (20px) settings cards with
    `>= 44px` rows, hairline dividers, trailing controls, and interactive disclosure rows.
  - `RibbonCheckbox` (`CheckboxChoice`) and `RibbonCheckboxGroup`: unified 16px rounded-square
    checkbox (`--as-radius-compact`) with `<V2Icon name="check" size={11} />` (or `minus` for
    `'mixed'`) so View-tab and form checkboxes match across `docs`, `sheets`, and `slides`.
  - `SwitchToggle`: `36×20px` capsule switch (`role="switch"`) for inset setting rows.
  - `PillToggle`: `26px` capsule toggle button (`aria-pressed`) for toolbars and filter bars.
- **CSS classes (`v2-surface.css`)**:
  - `.as-v2-inset-section`, `.as-v2-inset-section-title`, `.as-v2-inset-footer`,
    `.as-v2-inset-group`, `.as-v2-inset-row` (`--interactive`, `--stacked`),
    `.as-v2-inset-row-leading`, `.as-v2-inset-row-icon`, `.as-v2-inset-row-copy`,
    `.as-v2-inset-row-label`, `.as-v2-inset-row-desc`, `.as-v2-inset-row-control`
  - `.as-v2-check-grid`, `.as-v2-check` (`--form`, `.is-checked`), `.as-v2-check-box`,
    `.as-v2-switch` (`.is-checked`), `.as-v2-switch-thumb`, `.as-v2-pill-toggle` (`.is-active`),
    `.as-v2-segmented`, `.as-v2-segmented-item` (`.is-active`).

