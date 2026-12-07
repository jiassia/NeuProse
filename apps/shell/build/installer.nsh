!include "LogicLib.nsh"
!include "WinMessages.nsh"
!include "StrFunc.nsh"
!include "nsProcess.nsh"

!define NEUPROSE_NSIS_DIR "${__FILEDIR__}"

!macro NeuproseKillHelper NAME
  ${nsProcess::FindProcess} "${NAME}" $R0
  ${if} $R0 == 0
    ${nsProcess::KillProcess} "${NAME}" $R0
    Sleep 300
  ${endIf}
!macroend

!macro customCheckAppRunning
  ${nsProcess::FindProcess} "${APP_EXECUTABLE_FILENAME}" $R0
  ${if} $R0 == 0
    ${if} ${isUpdated}
      Sleep 1000
      Goto neuproseStopApp
    ${endIf}
    MessageBox MB_OKCANCEL|MB_ICONEXCLAMATION "$(appRunning)" /SD IDOK IDOK neuproseStopApp
    Quit

    neuproseStopApp:
    DetailPrint "$(appClosing)"
    ${nsProcess::CloseProcess} "${APP_EXECUTABLE_FILENAME}" $R0
    Sleep 300
    StrCpy $R1 0

    neuproseWaitLoop:
      IntOp $R1 $R1 + 1
      ${nsProcess::FindProcess} "${APP_EXECUTABLE_FILENAME}" $R0
      ${if} $R0 == 0
        Sleep 1000
        ${nsProcess::KillProcess} "${APP_EXECUTABLE_FILENAME}" $R0
        ${nsProcess::FindProcess} "${APP_EXECUTABLE_FILENAME}" $R0
        ${if} $R0 == 0
          DetailPrint `Waiting for "${PRODUCT_NAME}" to close.`
          Sleep 2000
        ${else}
          Goto neuproseAppClosed
        ${endIf}
      ${else}
        Goto neuproseAppClosed
      ${endIf}
      ${if} $R1 > 1
        MessageBox MB_RETRYCANCEL|MB_ICONEXCLAMATION "$(appCannotBeClosed)" /SD IDCANCEL IDRETRY neuproseWaitLoop
        Quit
      ${else}
        Goto neuproseWaitLoop
      ${endIf}
    neuproseAppClosed:
  ${endIf}
  !insertmacro NeuproseKillHelper "xlsx-sidecar.exe"
  !insertmacro NeuproseKillHelper "win-ocr.exe"
  !insertmacro NeuproseKillInstallTree
  ${nsProcess::Unload}
  !ifndef BUILD_UNINSTALLER
    # CHECK_APP_RUNNING is the last hook electron-builder runs before uninstallOldVersion, and the
    # first one after its template defined extractUsing7za.
    !insertmacro NeuprosePrepareUpgrade
    !ifndef NEUPROSE_EXTRACT_OVERRIDDEN
      !define NEUPROSE_EXTRACT_OVERRIDDEN
      !include "${NEUPROSE_NSIS_DIR}\neuprose-extract.nsh"
    !endif
  !endif
!macroend

# The Agent runtime and its tools (node.exe, rg.exe, OpenConsole.exe, python.exe, the LaTeX
# sandbox) keep running after the main window is gone and hold files open, which makes the
# old-version uninstall fail and retry. Their names are generic (a developer's own node.exe), so
# they are only killed when their executable lives under this install directory. PowerShell is
# started only when one of those names is running at all.
!macro NeuproseIfRunning NAME LABEL
  ${nsProcess::FindProcess} "${NAME}" $R0
  StrCmp $R0 0 ${LABEL}
!macroend

!macro NeuproseKillInstallTree
  !insertmacro NeuproseIfRunning "node.exe" neuproseTreeKill
  !insertmacro NeuproseIfRunning "rg.exe" neuproseTreeKill
  !insertmacro NeuproseIfRunning "OpenConsole.exe" neuproseTreeKill
  !insertmacro NeuproseIfRunning "python.exe" neuproseTreeKill
  !insertmacro NeuproseIfRunning "pythonw.exe" neuproseTreeKill
  !insertmacro NeuproseIfRunning "libreoffice-kit.exe" neuproseTreeKill
  !insertmacro NeuproseIfRunning "NeuProseLatexSandbox.exe" neuproseTreeKill
  Goto neuproseTreeDone
  neuproseTreeKill:
    # The path travels in an environment variable so quotes or $ in it cannot break the command.
    System::Call 'kernel32::SetEnvironmentVariable(t "NEUPROSE_INSTALL_ROOT", t "$INSTDIR")'
    nsExec::Exec `"$SYSDIR\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -NonInteractive -Command "$$r = $$env:NEUPROSE_INSTALL_ROOT.TrimEnd([char]92) + [char]92; Get-CimInstance Win32_Process | Where-Object { $$_.ExecutablePath -and $$_.ExecutablePath.StartsWith($$r, [StringComparison]::OrdinalIgnoreCase) } | ForEach-Object { Stop-Process -Id $$_.ProcessId -Force -ErrorAction SilentlyContinue }"`
    Pop $R0
    Sleep 300
  neuproseTreeDone:
!macroend

# Broadcasts WM_SETTINGCHANGE "Environment" after a PATH edit. SMTO_ABORTIFHUNG skips hung
# windows; NSIS `SendMessage /TIMEOUT` waits the full timeout for each of them, which took 45 s on
# a desktop with a few unresponsive windows (and ran twice per upgrade).
!macro NeuproseBroadcastEnvironment
  System::Call 'user32::SendMessageTimeout(p ${HWND_BROADCAST}, i ${WM_WININICHANGE}, p 0, t "Environment", i 0x2, i 1000, p 0)'
!macroend

!define NEUPROSE_PATH_MAX 7900

!macro NeuproseForEachAssociation ACTION
  !insertmacro ${ACTION} "docx"
  !insertmacro ${ACTION} "xlsx"
  !insertmacro ${ACTION} "xlsm"
  !insertmacro ${ACTION} "pptx"
  !insertmacro ${ACTION} "xls"
  !insertmacro ${ACTION} "csv"
  !insertmacro ${ACTION} "tsv"
  !insertmacro ${ACTION} "ods"
  !insertmacro ${ACTION} "ots"
  !insertmacro ${ACTION} "odt"
  !insertmacro ${ACTION} "ott"
  !insertmacro ${ACTION} "hwpx"
  !insertmacro ${ACTION} "hwp"
  !insertmacro ${ACTION} "odp"
  !insertmacro ${ACTION} "otp"
  !insertmacro ${ACTION} "pdf"
  !insertmacro ${ACTION} "tex"
  !insertmacro ${ACTION} "md"
  !insertmacro ${ACTION} "markdown"
!macroend

!macro NeuproseCaptureAssociation EXT
  ClearErrors
  ReadRegStr $0 HKCU "${INSTALL_REGISTRY_KEY}\PreviousAssociations" "${EXT}"
  ${If} ${Errors}
    ReadRegStr $0 HKCU "Software\Classes\.${EXT}" ""
  ${EndIf}
  WriteINIStr "$PLUGINSDIR\neuprose-associations.ini" "CurrentUser" "${EXT}" "$0"
  ClearErrors
  ReadRegStr $0 HKLM "${INSTALL_REGISTRY_KEY}\PreviousAssociations" "${EXT}"
  ${If} ${Errors}
    ReadRegStr $0 HKLM "Software\Classes\.${EXT}" ""
  ${EndIf}
  WriteINIStr "$PLUGINSDIR\neuprose-associations.ini" "all" "${EXT}" "$0"
!macroend

!macro NeuproseStoreAssociation EXT
  ReadINIStr $0 "$PLUGINSDIR\neuprose-associations.ini" "$installMode" "${EXT}"
  WriteRegStr SHELL_CONTEXT "${INSTALL_REGISTRY_KEY}\PreviousAssociations" "${EXT}" "$0"
!macroend

!macro NeuproseRestoreAssociation EXT
  ReadRegStr $0 SHELL_CONTEXT "Software\Classes\.${EXT}" ""
  ${If} $0 == "Neuprose.${EXT}"
    ClearErrors
    ReadRegStr $1 SHELL_CONTEXT "${INSTALL_REGISTRY_KEY}\PreviousAssociations" "${EXT}"
    ${If} ${Errors}
    ${OrIf} $1 == ""
      DeleteRegValue SHELL_CONTEXT "Software\Classes\.${EXT}" ""
    ${Else}
      WriteRegStr SHELL_CONTEXT "Software\Classes\.${EXT}" "" "$1"
    ${EndIf}
  ${EndIf}
!macroend

!macro customInit
  InitPluginsDir
  !insertmacro NeuproseForEachAssociation NeuproseCaptureAssociation
!macroend

!macro NeuproseRegisterShellNew EXT PROGID
  WriteRegStr SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}\ShellNew" "FileName" "$INSTDIR\resources\shell-new\blank.${EXT}"
!macroend

!macro NeuproseUnregisterShellNew EXT PROGID
  ReadRegStr $0 SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}\ShellNew" "FileName"
  ${If} $0 == "$INSTDIR\resources\shell-new\blank.${EXT}"
    DeleteRegKey SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}\ShellNew"
    DeleteRegKey /ifempty SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}"
  ${EndIf}
!macroend

!macro customInstall
  Push $0
  !insertmacro NeuproseForEachAssociation NeuproseStoreAssociation
  Pop $0
  Push "$INSTDIR\resources\cli"
  Call NeuproseAddToUserPath
  !insertmacro NeuproseRegisterShellNew "docx" "Neuprose.docx"
  !insertmacro NeuproseRegisterShellNew "xlsx" "Neuprose.xlsx"
  !insertmacro NeuproseRegisterShellNew "pptx" "Neuprose.pptx"
  !insertmacro UPDATEFILEASSOC
!macroend

!macro customUnInstall
  Push $0
  Push $1
  !insertmacro NeuproseForEachAssociation NeuproseRestoreAssociation
  ${IfNot} ${isUpdated}
    IfFileExists "$INSTDIR\resources\agent-runtime\node.exe" 0 +3
      nsExec::ExecToLog `"$INSTDIR\resources\agent-runtime\node.exe" -e "require('fs').rmSync(process.argv[1],{recursive:true,force:true})" "$INSTDIR\resources\agent-runtime\node_modules"`
      Pop $0
  ${EndIf}
  Pop $1
  Pop $0
  Push "$INSTDIR\resources\cli"
  Call un.NeuproseRemoveFromUserPath
  Push $0
  !insertmacro NeuproseUnregisterShellNew "docx" "Neuprose.docx"
  !insertmacro NeuproseUnregisterShellNew "xlsx" "Neuprose.xlsx"
  !insertmacro NeuproseUnregisterShellNew "pptx" "Neuprose.pptx"
  Pop $0
  !insertmacro UPDATEFILEASSOC
!macroend

!ifndef BUILD_UNINSTALLER
${StrStr}
${StrRep}

Function NeuproseAddToUserPath
  Exch $0
  Push $1
  Push $2
  Push $3
  ReadRegStr $1 HKCU "Environment" "Path"
  StrLen $2 $1
  IntCmp $2 ${NEUPROSE_PATH_MAX} done 0 done
  ${StrStr} $3 ";$1;" ";$0;"
  StrCmp $3 "" 0 done
  StrCmp $1 "" 0 +3
    StrCpy $1 "$0"
    Goto write
  StrCpy $1 "$1;$0"
write:
  WriteRegExpandStr HKCU "Environment" "Path" $1
  !insertmacro NeuproseBroadcastEnvironment
done:
  Pop $3
  Pop $2
  Pop $1
  Pop $0
FunctionEnd

# Same edit as un.NeuproseRemoveFromUserPath, without the broadcast: the installer re-adds the
# entry (and broadcasts once) a few seconds later.
Function NeuproseRemoveFromUserPath
  Exch $0
  Push $1
  Push $2
  ReadRegStr $1 HKCU "Environment" "Path"
  StrCmp $1 "" done
  ${StrStr} $2 ";$1;" ";$0;"
  StrCmp $2 "" done
  StrCpy $1 ";$1;"
  ${StrRep} $1 $1 ";$0;" ";"
  StrCpy $1 $1 -1
  StrCpy $1 $1 "" 1
  WriteRegExpandStr HKCU "Environment" "Path" $1
done:
  Pop $2
  Pop $1
  Pop $0
FunctionEnd

# Upgrade fast path, run right before electron-builder's uninstallOldVersion.
#
# The previous version's uninstaller (which cannot be changed after release) moves every file of
# the old install one by one with an interpreted NSIS loop, then deletes them, and broadcasts a
# PATH change that waits on hung windows. For a 35k-file install that is the bulk of the upgrade.
# So before it runs:
#  - the old install's resources folder (all but ~100 of its files) is moved aside with a single
#    same-volume rename. The rename fails as a whole if any file inside is open (even with
#    FILE_SHARE_DELETE), so it is at least as strict as the uninstaller's per-file renames and
#    keeps its all-or-nothing guarantee; on failure nothing changes and the old uninstaller does
#    the full job as before. (Neither check sees a running exe; NeuproseKillInstallTree has
#    stopped those.)
#  - its CLI folder is dropped from the user PATH so the old uninstaller finds nothing to remove and
#    skips its broadcast. customInstall adds the new entry back.
# customUnInstallCheck puts both back if the old uninstaller fails, and otherwise deletes the moved
# folder in the background.
Var neuproseRenameRetry
Var neuproseOldInstallDir
Var neuproseOldResources
Var neuproseOldPathEntry

!macro NeuprosePrepareUpgrade
  Push $R2
  Push $R3
  StrCpy $neuproseOldInstallDir ""
  StrCpy $neuproseOldResources ""
  StrCpy $neuproseOldPathEntry ""
  ReadRegStr $R2 SHELL_CONTEXT "${UNINSTALL_REGISTRY_KEY}" UninstallString
  ReadRegStr $R3 SHELL_CONTEXT "${INSTALL_REGISTRY_KEY}" InstallLocation
  ${if} $R2 != ""
  ${andIf} $R3 != ""
  ${andIf} ${FileExists} "$R3\${UNINSTALL_FILENAME}"
  ${andIf} ${FileExists} "$R3\resources\app.asar"
    StrCpy $neuproseOldInstallDir $R3
    StrCpy $R2 "$R3.old-res"
    ${if} ${FileExists} "$R2\*.*"
      # Left over from an interrupted earlier upgrade.
      RMDir /r "$R2"
    ${endIf}
    ClearErrors
    Rename "$R3\resources" "$R2"
    ${ifNot} ${Errors}
      StrCpy $neuproseOldResources $R2
      Push "$R3\resources\cli"
      Call NeuproseRemoveFromUserPath
      StrCpy $neuproseOldPathEntry "$R3\resources\cli"
    ${endIf}
  ${endIf}
  ClearErrors
  Pop $R3
  Pop $R2
!macroend

!macro NeuproseRestoreUpgrade
  ${if} $neuproseOldResources != ""
    ${ifNot} ${FileExists} "$neuproseOldInstallDir\resources\*.*"
      Rename "$neuproseOldResources" "$neuproseOldInstallDir\resources"
    ${endIf}
    StrCpy $neuproseOldResources ""
  ${endIf}
  ${if} $neuproseOldPathEntry != ""
    Push $neuproseOldPathEntry
    Call NeuproseAddToUserPath
    StrCpy $neuproseOldPathEntry ""
  ${endIf}
!macroend

!macro NeuproseFinishUpgrade
  ${if} $neuproseOldResources != ""
    Push $neuproseOldResources
    Call NeuproseDeleteInBackground
    StrCpy $neuproseOldResources ""
  ${endIf}
!macroend

# Same handling as electron-builder's handleUninstallResult, plus the upgrade fast path above.
!macro customUnInstallCheck
  ${if} ${Errors}
    DetailPrint `Uninstall was not successful. Not able to launch uninstaller!`
    !insertmacro NeuproseFinishUpgrade
  ${elseIf} $R0 != 0
    !insertmacro NeuproseRestoreUpgrade
    MessageBox MB_OK|MB_ICONEXCLAMATION "$(uninstallFailed): $R0"
    DetailPrint `Uninstall was not successful. Uninstaller error code: $R0.`
    SetErrorLevel 2
    Quit
  ${else}
    !insertmacro NeuproseFinishUpgrade
  ${endIf}
!macroend
!endif

# Deletes a folder this script moved out of the install, without waiting for it: a hidden
# `rd /s /q` keeps running after the installer exits. The path is passed via the environment so
# cmd never parses it. Falls back to a synchronous delete if the shell refuses to start cmd.
!macro NeuproseDefineDeleteInBackground UN
Function ${UN}NeuproseDeleteInBackground
  Exch $0
  Push $1
  StrCpy $1 $OUTDIR
  SetOutPath $TEMP
  System::Call 'kernel32::SetEnvironmentVariable(t "NEUPROSE_TRASH_DIR", t r0)'
  ClearErrors
  ExecShell "open" "$SYSDIR\cmd.exe" '/d /q /c rd /s /q "%NEUPROSE_TRASH_DIR%"' SW_HIDE
  ${if} ${Errors}
    RMDir /r $0
  ${endIf}
  ClearErrors
  SetOutPath $1
  Pop $1
  Pop $0
FunctionEnd
!macroend

!ifndef BUILD_UNINSTALLER
  !insertmacro NeuproseDefineDeleteInBackground ""
!else
  !insertmacro NeuproseDefineDeleteInBackground "un."
!endif

!ifdef BUILD_UNINSTALLER
${UnStrStr}
${UnStrRep}

Function un.NeuproseRemoveFromUserPath
  Exch $0
  Push $1
  Push $2
  ReadRegStr $1 HKCU "Environment" "Path"
  StrCmp $1 "" done
  ${UnStrStr} $2 ";$1;" ";$0;"
  StrCmp $2 "" done
  StrCpy $1 ";$1;"
  ${UnStrRep} $1 $1 ";$0;" ";"
  StrCpy $1 $1 -1
  StrCpy $1 $1 "" 1
  WriteRegExpandStr HKCU "Environment" "Path" $1
  !insertmacro NeuproseBroadcastEnvironment
done:
  Pop $2
  Pop $1
  Pop $0
FunctionEnd

# Upgrade path of the uninstaller (run by the next version's installer with --updated). The
# template moves every file into $PLUGINSDIR one by one so it can roll back if one is in use, then
# deletes them. Moving the resources folder aside first is one rename that fails as a unit if a
# file inside is open; the template's loop then only handles the ~100 top-level files, and
# rolling back puts the folder back too. Without --updated the template behaviour is unchanged.
!macro customRemoveFiles
  ${if} ${isUpdated}
    StrCpy $R6 ""
    ${if} ${FileExists} "$INSTDIR\resources\*.*"
      StrCpy $R7 "$INSTDIR.old-res"
      ${if} ${FileExists} "$R7\*.*"
        RMDir /r "$R7"
      ${endIf}
      ClearErrors
      Rename "$INSTDIR\resources" "$R7"
      ${ifNot} ${Errors}
        StrCpy $R6 $R7
      ${endIf}
    ${endIf}
    CreateDirectory "$PLUGINSDIR\old-install"
    Push ""
    Call un.atomicRMDir
    Pop $R0
    ${if} $R0 != 0
      DetailPrint "File is busy, aborting: $R0"
      Push ""
      Call un.restoreFiles
      Pop $R0
      ${if} $R6 != ""
        Rename "$R6" "$INSTDIR\resources"
      ${endIf}
      Abort `Can't rename "$INSTDIR" to "$PLUGINSDIR\old-install".`
    ${endIf}
    ${if} $R6 != ""
      Push $R6
      Call un.NeuproseDeleteInBackground
    ${endIf}
  ${else}
    # A moved-aside folder whose background delete never finished.
    ${if} ${FileExists} "$INSTDIR.old-res\*.*"
      RMDir /r "$INSTDIR.old-res"
    ${endIf}
  ${endIf}
  SetOutPath $TEMP
  RMDir /r $INSTDIR
!macroend
!endif
