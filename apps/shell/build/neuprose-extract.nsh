# Replaces electron-builder's extractUsing7za (templates/nsis/include/extractAppPackage.nsh).
# Included from customCheckAppRunning in installer.nsh: that hook is expanded after the template
# defines the macro and before installApplicationFiles uses it.
#
# The template extracts the app into $PLUGINSDIR (under %TEMP%) and then copies the ~21k files
# into $INSTDIR with `CopyFiles`, a shell file operation that ran at 50-130 files/s here: about
# 5 of the 7 minutes of a fresh install, after which the temp copy is deleted again. This version
# extracts into a staging folder inside $INSTDIR and moves its top-level entries into place with
# same-volume renames, so every file is written once and inherits the install folder's ACL.
#
# The template's copy is atomic: it fails instead of overwriting a file that is in use. That still
# holds here. On an upgrade the old uninstaller has emptied $INSTDIR, and a rename never replaces
# an existing entry. Whatever cannot be renamed (an entry that already exists, e.g. a reinstall
# over files without an uninstaller) goes through the template's copy-with-retry path.
!ifmacrodef extractUsing7za
  !macroundef extractUsing7za
!else
  !error "electron-builder no longer defines extractUsing7za: review build/neuprose-extract.nsh"
!endif

!macro extractUsing7za FILE
  Push $R2
  Push $R3
  Push $R4
  Push $R5
  StrCpy $R0 $OUTDIR
  # Fresh install, or an upgrade whose old uninstaller has already emptied $INSTDIR: nothing can
  # be in use, so extract straight into place. Staging + rename is only needed when an existing
  # app is present. (Measured: staging lost ~6 minutes here because Defender still held the just
  # extracted files open, every rename failed and the slow CopyFiles fallback ran.)
  ${ifNot} ${FileExists} "$R0\${APP_EXECUTABLE_FILENAME}"
  ${andIfNot} ${FileExists} "$R0\resources\app.asar"
    SetOutPath "$R0"
    Nsis7z::Extract "${FILE}"
    Goto neuproseExtractDone
  ${endIf}
  # Short name: the deepest packaged file is ~200 characters below $INSTDIR, and the staging
  # prefix must not push it past MAX_PATH (the template's %TEMP% prefix is no shorter).
  StrCpy $R2 "$R0\~ns"
  RMDir /r "$R2"
  CreateDirectory "$R2"
  StrCpy $neuproseRenameRetry 0
  SetOutPath "$R2"
  Nsis7z::Extract "${FILE}"
  SetOutPath "$R0"

  # Move each top-level entry into place. Entries are renamed while the folder is enumerated, so
  # passes repeat until one finds staging empty or moves nothing.
  neuproseMovePass:
    StrCpy $R1 0
    StrCpy $R3 0
    FindFirst $R4 $R5 "$R2\*.*"
    neuproseMoveLoop:
      StrCmp $R5 "" neuproseMoveDone
      StrCmp $R5 "." neuproseMoveNext
      StrCmp $R5 ".." neuproseMoveNext
      IntOp $R1 $R1 + 1
      ClearErrors
      Rename "$R2\$R5" "$R0\$R5"
      IfErrors neuproseMoveNext
      IntOp $R3 $R3 + 1
    neuproseMoveNext:
      ClearErrors
      FindNext $R4 $R5
      Goto neuproseMoveLoop
    neuproseMoveDone:
    FindClose $R4
    ${if} $R1 != 0
    ${andIf} $R3 != 0
      Goto neuproseMovePass
    ${endIf}
    # Nothing moved but entries remain: usually an antivirus scan still holding new files open.
    # Wait and retry for up to ~15 s before the slow copy fallback.
    ${if} $R1 != 0
      IntOp $neuproseRenameRetry $neuproseRenameRetry + 1
      ${if} $neuproseRenameRetry < 15
        Sleep 1000
        Goto neuproseMovePass
      ${endIf}
    ${endIf}

  # Entries still in staging could not be renamed: copy them over, as the template does.
  ${if} $R1 != 0
    StrCpy $R1 0
    neuproseCopyLoop:
      IntOp $R1 $R1 + 1
      ClearErrors
      CopyFiles /SILENT "$R2\*" "$R0"
      IfErrors 0 neuproseCopyDone
      DetailPrint `Can't modify "${PRODUCT_NAME}"'s files.`
      ${if} $R1 < 5
        Sleep 1000
        Goto neuproseCopyLoop
      ${endIf}
      MessageBox MB_RETRYCANCEL|MB_ICONEXCLAMATION "$(appCannotBeClosed)" /SD IDRETRY IDCANCEL neuproseCopyAbort
      # Last resort, as in the template: overwrite in place, ignoring errors.
      Nsis7z::Extract "${FILE}"
      Goto neuproseCopyDone
    neuproseCopyAbort:
      SetErrorLevel 2
      Quit
    neuproseCopyDone:
  ${endIf}

  RMDir /r "$R2"
  neuproseExtractDone:
  ClearErrors
  Pop $R5
  Pop $R4
  Pop $R3
  Pop $R2
!macroend
