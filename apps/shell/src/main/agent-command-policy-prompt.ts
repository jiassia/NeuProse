const FILE_BROKER_GUIDANCE =
  'Files outside the workspace: use files_import to copy material from authorized folders into the workspace, process it there with your own scripts, then files_commit to save results to an authorized folder (mode "create" for new files, "replace" to overwrite after import; replaced versions can be restored with files_restore); files_list_grants shows what is available. '

export function buildFilePolicyPrompt(mode?: 'ask' | 'auto' | 'full'): string {
  if (mode === 'full') {
    return (
      'File policy: command mode is full access (danger-full-access) — native write/edit tools and program execution tools are not restricted by the file sandbox and run without per-command approval prompts. ' +
      'Host document and file-broker tools (office_open_document, office_duplicate_document, office_export_pdf, files_import, files_commit, files_restore) still enforce the host access policy, and files_commit snapshots replaced files in authorized folders. ' +
      'Prefer host document tools (office_save, office_export_pdf, office_duplicate_document) when updating or saving an open live document rather than overwriting it directly on disk. '
    )
  }
  if (mode === 'ask') {
    return (
      'File policy: native write/edit tools and program execution tools follow the workspace-write sandbox policy stated in your runtime context (the session workspace plus any additional writable folders it lists); reading is unrestricted. ' +
      'Commands require user approval in the panel before running and still execute inside the sandbox once allowed; if a command write outside the workspace is denied and the task genuinely requires it, use files_import/files_commit for authorized folders. ' +
      FILE_BROKER_GUIDANCE +
      'Create intermediate and result files in your working directory; when a write or approval is rejected by the user, report the refusal instead of working around it. '
    )
  }
  return (
    'File policy: native write/edit tools and program execution tools follow the workspace-write sandbox policy stated in your runtime context (the session workspace plus any additional writable folders it lists); reading is unrestricted. ' +
    'Approval prompts are disabled and sandbox escalation is not available. ' +
    FILE_BROKER_GUIDANCE +
    'Create intermediate and result files in your working directory; when a write elsewhere is denied, do not work around the policy: change documents through host tools (office_save, office_export_pdf, office_duplicate_document) or tell the user which folder needs access. '
  )
}
