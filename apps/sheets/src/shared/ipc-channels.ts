export const MAX_SAVE_EDITS = 1_000_000

export const SAVE_EDITS_INLINE_MAX = 10_000

export const SAVE_EDITS_CHUNK_MAX = 100_000
export const MAX_SAVE_EDITS_TOTAL = 10_000_000

export const SAVE_EDITS_CHUNK_JSON_MAX = 256_000_000

export const MAX_CSV_EXPORT_CHARS = 64_000_000

export const MAX_CREATE_DOCUMENT_TITLE_CHARS = 200
export const MAX_CREATE_DOCUMENT_CONTENT_CHARS = 2_000_000

export const MAX_PDF_TEMPLATE_CHARS = 12_000_000

export const HEADER_FOOTER_PICTURE_POSITION = /^[LCR][HF](EVEN|FIRST)?$/

export const IPC_CHANNELS = {
  selectWorkbook: 'workbook:select',
  openEncryptedWorkbook: 'workbook:open-encrypted',
  updateWorkbookPassword: 'workbook:update-password',

  selectWorkbooksForMerge: 'workbook:select-for-merge',

  openWorkbooksForMerge: 'workbook:open-for-merge',
  readWorkbookRange: 'workbook:read-range',
  readWorkbookFormulas: 'workbook:read-formulas',

  findWorkbookCells: 'workbook:find-cells',

  sidecarCrashed: 'workbook:sidecar-crashed',

  reopenWorkbook: 'workbook:reopen',

  importProgress: 'workbook:import-progress',

  cancelImport: 'workbook:cancel-import',
  readWorkbookRowOutline: 'workbook:read-row-outline',
  recalcWorkbook: 'workbook:recalc',
  listExternalLinks: 'workbook:list-external-links',
  updateExternalLinks: 'workbook:update-external-links',
  readExternalLinkUsage: 'workbook:read-external-link-usage',
  selectExternalLinkSource: 'workbook:select-external-link-source',

  listWorkbookTabs: 'workbook:list-tabs',
  armWorkbookPick: 'workbook:pick-arm',
  sendWorkbookPickSelection: 'workbook:pick-select',
  cancelWorkbookPick: 'workbook:pick-cancel',
  workbookPickArmed: 'workbook:pick-armed',
  workbookPickSelected: 'workbook:pick-selected',
  workbookPickCancelled: 'workbook:pick-cancelled',
  revealLinkSource: 'shell:reveal-link-source',
  readWorkbookMedia: 'workbook:read-media',
  readPivotDefinition: 'workbook:read-pivot-definition',

  readSlicerState: 'workbook:read-slicer-state',

  readWorkbookRedactions: 'workbook:read-redactions',

  readWorkbookQueries: 'workbook:read-queries',
  readLocalImage: 'shell:read-local-image',
  closeWorkbook: 'workbook:close',
  saveWorkbook: 'workbook:save',

  listWorkbookConnections: 'workbook:list-connections',

  refreshWorkbookConnection: 'workbook:refresh-connection',

  saveEditsBegin: 'workbook:save-edits-begin',
  saveEditsChunk: 'workbook:save-edits-chunk',
  saveEditsAbort: 'workbook:save-edits-abort',

  writeWorkbookRecovery: 'workbook:write-recovery',

  recoveryPrompt: 'workbook:recovery-prompt',
  recoveryPromptReply: 'workbook:recovery-prompt-reply',
  autoRenameWorkbook: 'workbook:auto-rename',
  workbookRenamed: 'workbook:renamed',
  pendingEditsChanged: 'workbook:pending-edits',
  closeSaveRequest: 'workbook:close-save-request',
  closeSaveResult: 'workbook:close-save-result',
  renderAgentPdf: 'workbook:render-agent-pdf',
  exportPdf: 'workbook:export-pdf',
  printWorkbook: 'workbook:print',
  listPrinters: 'workbook:list-printers',
  exportCsv: 'workbook:export-csv',
  csvSaveConfirm: 'workbook:csv-save-confirm',

  createDocument: 'workbook:create-document',
  openExternal: 'shell:open-external',
  menuAction: 'menu:action',
  userDisplayName: 'user:display-name',
  aiGetSettings: 'ai:get-settings',
  aiSetSettings: 'ai:set-settings',
  aiSettingsChanged: 'ai:settings-changed',
  aiOpenModelSettings: 'ai:open-model-settings',
  aiChat: 'ai:chat',
  aiStream: 'ai:stream',
  aiStreamCancel: 'ai:stream-cancel',
  aiStreamChunk: 'ai:stream-chunk',
  aiImageSearch: 'ai:image-search',
  aiFetchImage: 'ai:fetch-image',

  aiGenerateImage: 'sheets:ai-generate-image',

  mcpCommand: 'sheets:mcp-command',
  mcpResult: 'sheets:mcp-result',
  mcpReady: 'sheets:mcp-ready',

  captureScreenSources: 'sheets:capture-screen-sources',
  captureScreenSource: 'sheets:capture-screen-source',
  filesPick: 'sheets:files-pick',
  filesAdd: 'sheets:files-add',
  filesAddPastedImage: 'sheets:files-add-pasted-image',
  filesRead: 'sheets:files-read',
  filesReadImage: 'sheets:files-read-image',
} as const
