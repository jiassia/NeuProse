# electron-builder normally runs the old uninstaller before extracting the
# new payload. Defer replacement until both the new and old trees are intact.
!ifdef ZIP_COMPRESSION
  !error "Transactional replacement requires the embedded 7z target."
!endif
!ifdef APP_BUILD_DIR
  !error "An unpacked directory target cannot use the transactional installer."
!endif
!ifdef APP_PACKAGE_URL
  !error "The web installer is not covered by the local transaction."
!endif
!ifmacrondef uninstallOldVersion
  !error "Review the changed electron-builder NSIS template before packaging."
!endif
!macroundef uninstallOldVersion
Var /GLOBAL neuproseRegisteredRoot
!macro uninstallOldVersion ROOT_KEY
  ReadRegStr $R2 ${ROOT_KEY} "${UNINSTALL_REGISTRY_KEY}" UninstallString
  ReadRegStr $R3 ${ROOT_KEY} "${INSTALL_REGISTRY_KEY}" InstallLocation
  ${if} $R2 != ""
  ${orIf} $R3 != ""
    !if "${ROOT_KEY}" == "HKEY_CURRENT_USER"
      # electron-builder calls this second HKCU check only for an all-users install.
      # Never let a user-writable key authorize replacing a machine-wide path.
      MessageBox MB_OK|MB_ICONEXCLAMATION "A per-user NeuProse installation is already registered. Keep its scope; it cannot authorize an all-users replacement." /SD IDOK
      SetErrorLevel 2
      Quit
    !endif
    GetFullPathName $R4 "$INSTDIR"
    GetFullPathName $R5 "$R3"
    ${if} $R2 == ""
    ${orIf} $R3 == ""
    ${orIf} $R5 != $R4
    ${orIfNot} ${FileExists} "$R3\resources\app.asar"
    ${orIfNot} ${FileExists} "$R3\${UNINSTALL_FILENAME}"
      MessageBox MB_OK|MB_ICONEXCLAMATION "An existing installation cannot be safely replaced here. Keep its original location and scope, or uninstall it separately. If an earlier update was interrupted, its previous folder and recovery.json are in a .npu- folder beside the installation." /SD IDOK
      SetErrorLevel 2
      Quit
    ${endIf}
    StrCpy $neuproseRegisteredRoot "$R5"
  ${endIf}
  # Link (but never invoke) the template function; avoids warning 6010 under /WX.
  GetFunctionAddress $R0 uninstallOldVersion
  StrCpy $R0 0
  ClearErrors
!macroend

!ifmacrondef extractUsing7za
  !error "Review the changed electron-builder archive extractor."
!endif
!macroundef extractUsing7za
!ifndef NEUPROSE_INSTALLER_DECODER
  !define NEUPROSE_INSTALLER_DECODER "${NEUPROSE_NSIS_DIR}\..\..\..\node_modules\.neuprose-installer\7za.exe"
!endif
!macro extractUsing7za FILE
  SetOutPath "$PLUGINSDIR"
  File "/oname=neuprose-stage.ps1" "${NEUPROSE_NSIS_DIR}\neuprose-stage.ps1"
  File "/oname=neuprose-7za.exe" "${NEUPROSE_INSTALLER_DECODER}"
  File "/oname=neuprose-uninstall.bin" "${UNINSTALLER_OUT_FILE}"
  System::Call 'kernel32::SetEnvironmentVariable(t "NP_TX_TARGET", t "$INSTDIR")'
  System::Call 'kernel32::SetEnvironmentVariable(t "NP_TX_ARCHIVE", t "${FILE}")'
  System::Call 'kernel32::SetEnvironmentVariable(t "NP_TX_REGISTERED", t "$neuproseRegisteredRoot")'
  System::Call 'kernel32::SetEnvironmentVariable(t "NP_TX_EXE", t "${APP_EXECUTABLE_FILENAME}")'
  System::Call 'kernel32::SetEnvironmentVariable(t "NP_TX_UNINSTALLER", t "${UNINSTALL_FILENAME}")'
  nsExec::ExecToLog '"$SYSDIR\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$PLUGINSDIR\neuprose-stage.ps1"'
  Pop $R0
  ${if} $R0 != 0
    MessageBox MB_OK|MB_ICONEXCLAMATION "Installation did not complete. Check installation details for the status and recovery location." /SD IDOK
    SetErrorLevel 2
    Quit
  ${endIf}
  SetOutPath "$INSTDIR"
!macroend
