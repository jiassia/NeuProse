export { applyChromeTheme } from './chrome-theme'
export { AiPanelSideButton } from './AiPanelSideButton'
export { openAuthoredCitation, preserveAuthoredCitationSelection } from './open-authored-citation'
export { AiComposer } from './AiComposer'
export { AiQueueStrip } from './AiQueueStrip'
export { useChatRunQueue, type ChatRunQueue, type QueuedChatMessage } from './chat-run-queue'
export { AI_QUEUE_LABELS, type AiQueueStripLabels } from './strings-ai-queue'
export { AI_SKILLS_LABELS, type AiSkillsLabels } from './strings-ai-skills'
export { AiSkillsMenu, AiSkillChips, type AiSkillsMenuEntry } from './AiSkillsMenu'
export { AiUsageChip, addTokenUsage, formatTokenCount, type AiTokenUsageView } from './AiUsageChip'
export { AI_USAGE_LABELS, type AiUsageLabels } from './strings-ai-usage'
export { agentModelLabels } from './agent-model-labels'
export { AiScopeQuote, type AiScopeQuoteData } from './AiScopeQuote'
export {
  AI_CUSTOM_FONT_MAX_PX,
  AI_CUSTOM_FONT_MIN_PX,
  AI_FONT_BASE_PX,
  AI_FONT_SIZES,
  DEFAULT_AI_PANEL_PREFS,
  aiPanelFontPx,
  clampAiCustomFontSize,
  isAiFontSize,
  normalizeAiPanelPrefs,
  type AiFontSize,
  type AiPanelPrefs,
  type AiPanelSide,
} from './ai-panel-prefs'
export {
  applyAiPanelPrefs,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useAiPanelPrefs,
  useAiSidebarEnabled,
  aiPanelWidthAtPointer,
} from './ai-panel-prefs-store'
export {
  ColorPicker,
  THEME_COLORS,
  THEME_COLOR_SHADES,
  STANDARD_COLORS,
  type ColorPickerProps,
  type ColorPickerStrings,
  type ColorSwatch,
} from './color-picker'
export { installScreenTips } from './screentip'
export {
  SentAttachments,
  truncateCardName,
  formatAttachmentSize,
  AttachmentCardIcon,
  ATTACHMENT_IMAGE_EXTS,
  fileImageIcon,
  fileGeneralIcon,
  fileDocumentIcon,
  type AiAttachmentLike,
} from './ai-attachments'
export {
  AI_PANEL_WIDTH_DEFAULT,
  AI_PANEL_WIDTH_MIN,
  AI_PANEL_WIDTH_MAX,
  maxAiPanelWidth,
  clampAiPanelWidth,
  loadAiPanelWidth,
  saveAiPanelWidth,
} from './ai-panel-width'
export {
  installPopoverDismiss,
  useDismissablePopover,
  useEscapeToClose,
  type PopoverDismissOptions,
} from './popover-dismiss'
export {
  ComboBox,
  Dropdown,
  filterOptions,
  nextEnabledIndex,
  reconcileActiveIndex,
  type DropdownOption,
} from './dropdown'
export {
  ContextMenu,
  MenuPopover,
  MenuSurface,
  VIEWPORT_SAFE_MARGIN,
  clampAnchorMenuPosition,
  clampMenuPosition,
  clampSubmenuPosition,
  nextEnabledMenuRow,
  normalizeMenuEntries,
  type ClampedMenuBox,
  type ContextMenuProps,
  type MenuCustomItem,
  type MenuEntry,
  type MenuHeaderItem,
  type MenuItemIcon,
  type MenuLeafItem,
  type MenuPoint,
  type MenuPopoverProps,
  type MenuRect,
  type MenuSeparatorItem,
  type MenuSize,
  type MenuSubmenuItem,
  type MenuSurfaceProps,
  type NormalizedMenuRow,
  type SubmenuEntry,
} from './menu'
export {
  ConfirmDialog,
  ModalDialog,
  type ConfirmDialogProps,
  type ModalDialogProps,
  type ModalDialogSize,
} from './dialog'
export {
  CheckboxChoice,
  InsetGroup,
  InsetRow,
  InsetSection,
  PillToggle,
  RibbonCheckbox,
  RibbonCheckboxGroup,
  SwitchToggle,
  type InsetGroupProps,
  type InsetRowProps,
  type InsetSectionProps,
  type PillToggleProps,
  type RibbonCheckboxGroupProps,
  type RibbonCheckboxProps,
  type SwitchToggleProps,
} from './settings-controls'
export {
  FindPanel,
  type FindFocusRequest,
  type FindPanelStrings,
  type FindTarget,
} from './find-panel'
export { findInText, foldCase, isWordChar, type FindOptions } from './find-text'
export {
  useRibbonCollapse,
  RibbonCollapseButton,
  RibbonExpandButton,
  isRibbonCompactShortcut,
  isRibbonToggleShortcut,
  readRibbonCollapsed,
  readRibbonDensity,
  RIBBON_COMPACT_SHORTCUT,
  RIBBON_TOGGLE_SHORTCUT,
  type RibbonCollapse,
  type RibbonCollapseLabels,
  type RibbonDensity,
} from './ribbon-collapse'
export { AiTypingIndicator } from './AiTypingIndicator'
export { IconSend, IconStop, type IconProps } from './icons'
export { Markdown, type MarkdownNav } from './Markdown'
export { FILE_NAV_SCHEME, createFileNav, fileNavHref, parseFileNavHref } from './file-nav'
export { isSymbolFontFamily } from './symbol-fonts'
export { suggestFileName, type SuggestFileNameOptions } from './ai-naming-client'
export {
  BUILTIN_FONT_FAMILIES,
  fontFamiliesFor,
  partitionFontFamilies,
  systemFamiliesBesidesCandidates,
} from './font-list'
export {
  WORDART_PRESETS,
  wordArtSolidColor,
  wordArtStrokePx,
  type WordArtPreset,
} from './wordart-presets'
export {
  SHAPE_GALLERY_GROUPS,
  ShapePreview,
  shapeClipCss,
  shapePreviewBox,
  shapePreviewPath,
  type ShapeGalleryGroup,
  type ShapeGalleryShape,
} from './shape-gallery'
export {
  CropDialog,
  CutoutDialog,
  cropEdgeArrowDelta,
  cropEdgeValue,
  cropImagePng,
  DEFAULT_CUTOUT_TOLERANCE,
  nudgeCropEdge,
  CROP_EDGES,
  CROP_EDGE_STEP,
  CROP_EDGE_STEP_COARSE,
  type CropEdge,
  type CropFractions,
  type ImageDialogLabels,
} from './image-dialogs'
export { CROP_EDGE_LABELS } from './strings-crop-edges'
export { ImageViewer, type ImageViewerLabels } from './image-viewer'
export { trapTab, useModalKeys } from './modal-keys'
export {
  removeBackground,
  sampleBackgroundColors,
  type CutoutResult,
  type PixelImage,
  type RGB,
} from './cutout'
export {
  encodeAutoSaveOverride,
  isAutoSaveDefault,
  NO_AUTO_SAVE_DEFAULT,
  resolveAutoSave,
  useAutoSavePref,
  type AutoSaveDefault,
  type AutoSaveDefaultApi,
} from './auto-save-pref'
export {
  NOTCH,
  clampZoom,
  createWheelPager,
  createZoomWheelClassifier,
  notchStep,
  type ZoomWheelIntent,
} from './wheel-zoom'
export { AiModelPicker, type AiModelPickerBridge } from './AiModelPicker'
export {
  aiModelPickerGroups,
  aiModelPickerSelection,
  withAiModelSelection,
  type AiModelPickerGroup,
  type AiModelPickerSelection,
} from './ai-model-picker-options'
export { ProviderLogo } from './provider-logos'
export { useRedactLabelField } from './use-redact-label'
export type { RedactLabelField } from './use-redact-label'
export { useScrollWindow } from './scroll-window'
export {
  SpringValue,
  TokenPacemaker,
  MotionPolicy,
  FocusArbiter,
  createPillState,
  reducePill,
  type MotionMode,
  type ScopeIdentity,
  type SpringOptions,
  type TokenPacemakerOptions,
  type TokenPacemakerSnapshot,
  type MotionPolicyOptions,
  type TargetCandidate,
  type PillPhase,
  type PillState,
  type PillEvent,
} from './motion/motion-runtime'
export { useReducedMotion, useSpringValue, useTokenPacemaker } from './motion/useMotion'
export {
  diagonalCellDelayMs,
  type ModuleKind,
  type VisualPhase,
  type VisualIdentity,
  type CanvasAnchor,
  type VisualOperation,
  type CanvasMotionAdapter,
} from './motion/canvas-contract'
export {
  V2_ICON_NAMES,
  V2_SYMBOL_COUNT,
  V2SpriteRoot,
  V2Icon,
  resolveV2SymbolId,
  hasV2Icon,
  type V2IconName,
  type V2IconProps,
} from './v2-sprite'
export {
  V2RoleNodeSvg,
  V2ModuleNodeSvg,
  type V2RoleNodeId,
  type V2ModuleNodeId,
  type V2NodeSvgProps,
  type V2RoleNodeSvgProps,
  type V2ModuleNodeSvgProps,
} from './v2-nodes'
export * from './v3'
export * from './ribbon-adaptive'

