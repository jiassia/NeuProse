!include "LogicLib.nsh"
!include "WinMessages.nsh"
!include "StrFunc.nsh"
!include "nsProcess.nsh"

!define NEUPROSE_NSIS_DIR "${__FILEDIR__}"

# Never kill an editor or a similarly named helper. Wait for normal save/quit;
# unattended installs must abort safely when the application remains open.
!macro customCheckAppRunning
  StrCpy $R1 0
  neuproseCheckRunning:
  ${nsProcess::FindProcess} "${APP_EXECUTABLE_FILENAME}" $R0
  ${if} $R0 == 0
    IntOp $R1 $R1 + 1
    ${if} $R1 < 10
      Sleep 500
      Goto neuproseCheckRunning
    ${endIf}
    MessageBox MB_RETRYCANCEL|MB_ICONEXCLAMATION "$(appCannotBeClosed)" /SD IDCANCEL IDRETRY neuproseCheckRunning
    SetErrorLevel 2
    Quit
  ${endIf}
  ${nsProcess::Unload}
  !ifndef BUILD_UNINSTALLER
    !ifndef NEUPROSE_EXTRACT_OVERRIDDEN
      !define NEUPROSE_EXTRACT_OVERRIDDEN
      !include "${NEUPROSE_NSIS_DIR}\neuprose-extract.nsh"
    !endif
  !endif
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
  # Cleanup is deliberately after registration, shortcuts and the new uninstaller.
  # A failed cleanup retains the old tree and never reverses a completed commit.
  ReadRegStr $R1 SHELL_CONTEXT "${INSTALL_REGISTRY_KEY}" InstallLocation
  ReadRegStr $R2 SHELL_CONTEXT "${UNINSTALL_REGISTRY_KEY}" UninstallString
  ${if} $R1 == $INSTDIR
  ${andIf} $R2 != ""
    nsExec::ExecToLog '"$SYSDIR\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$PLUGINSDIR\neuprose-stage.ps1" -Finish'
    Pop $R0
    StrCmp $R0 0 +2
      DetailPrint "Previous installation retained: cleanup did not complete."
  ${else}
    DetailPrint "New installation registration could not be confirmed; preserving the previous tree."
    SetErrorLevel 2
    Quit
  ${endIf}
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

# Use the standard uninstaller for the registered app directory only. Never
# discover or recursively delete sibling backup directories by name.
!endif
