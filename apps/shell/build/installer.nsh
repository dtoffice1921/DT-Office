; Keeps the dtoffice document CLI (resources\cli, holding dtoffice.cmd and the
; extension-less dtoffice for Git Bash plus the genoffice aliases) on the installing user's PATH for the
; lifetime of the install. The value is read and written unexpanded
; (REG_EXPAND_SZ) so entries such as %USERPROFILE%\bin survive, and Explorer
; is told about the change so terminals opened afterwards see it.
; electron-builder compiles the script twice (the second pass, with
; BUILD_UNINSTALLER, only produces the uninstaller); an unreferenced function
; in either pass is a warning makensis treats as an error, hence the guards.
!include "WinMessages.nsh"
!include "StrFunc.nsh"
!include "nsProcess.nsh"

!macro GenOfficeKillHelper NAME
  ${nsProcess::FindProcess} "${NAME}" $R0
  ${if} $R0 == 0
    ${nsProcess::KillProcess} "${NAME}" $R0
    Sleep 300
  ${endIf}
!macroend

!macro GenOfficeStopAppBinary EXE_NAME LABEL_PREFIX
  ${nsProcess::FindProcess} "${EXE_NAME}" $R0
  ${if} $R0 == 0
    ${if} ${isUpdated}
      ; let the app finish quitting on its own
      Sleep 1000
      Goto genofficeStopApp_${LABEL_PREFIX}
    ${endIf}
    MessageBox MB_OKCANCEL|MB_ICONEXCLAMATION "$(appRunning)" /SD IDOK IDOK genofficeStopApp_${LABEL_PREFIX}
    Quit

    genofficeStopApp_${LABEL_PREFIX}:
    DetailPrint "$(appClosing)"
    ${nsProcess::CloseProcess} "${EXE_NAME}" $R0
    Sleep 300
    StrCpy $R1 0

    genofficeWaitLoop_${LABEL_PREFIX}:
      IntOp $R1 $R1 + 1
      ${nsProcess::FindProcess} "${EXE_NAME}" $R0
      ${if} $R0 == 0
        Sleep 1000
        ${nsProcess::KillProcess} "${EXE_NAME}" $R0
        ${nsProcess::FindProcess} "${EXE_NAME}" $R0
        ${if} $R0 == 0
          DetailPrint `Waiting for "${PRODUCT_NAME}" to close.`
          Sleep 2000
        ${else}
          Goto genofficeAppClosed_${LABEL_PREFIX}
        ${endIf}
      ${else}
        Goto genofficeAppClosed_${LABEL_PREFIX}
      ${endIf}
      ${if} $R1 > 1
        MessageBox MB_RETRYCANCEL|MB_ICONEXCLAMATION "$(appCannotBeClosed)" /SD IDCANCEL IDRETRY genofficeWaitLoop_${LABEL_PREFIX}
        Quit
      ${else}
        Goto genofficeWaitLoop_${LABEL_PREFIX}
      ${endIf}
    genofficeAppClosed_${LABEL_PREFIX}:
  ${endIf}
!macroend

!ifndef BUILD_UNINSTALLER
; Node's spawn() quotes /D=<path> when the install path contains spaces
; (e.g. "DT Office"), so electron-builder's GetDParameter leaves a trailing quote
; on $INSTDIR during auto-updates. Strip surrounding quotes right after initMultiUser.
!macro customInit
  StrCpy $R0 $INSTDIR 1 -1
  ${if} $R0 == '"'
    StrCpy $INSTDIR $INSTDIR -1
  ${endIf}
  StrCpy $R0 $INSTDIR 1 0
  ${if} $R0 == '"'
    StrCpy $INSTDIR $INSTDIR "" 1
  ${endIf}
!macroend
!endif

; electron-builder's stock CHECK_APP_RUNNING runs powershell.exe via nsExec
; (CREATE_NEW_CONSOLE + SW_HIDE); Windows Terminal as default host ignores
; SW_HIDE, so every silent update flashed a PowerShell window. nsProcess does
; the same work in-process. Used by both the installer and the uninstaller.
!macro customCheckAppRunning
  !ifndef BUILD_UNINSTALLER
    ; When allowToChangeInstallationDirectory is enabled, assistedInstaller's
    ; instFilesPre appends "\DTOffice" if the existing InstallLocation doesn't
    ; contain "DTOffice" (e.g., upgrades from "GenOffice" or custom folders).
    ; Restore the exact existing install folder so manual upgrades stay in-place.
    ${ifNot} ${Silent}
    ${andIfNot} ${isUpdated}
      ReadRegStr $R0 SHELL_CONTEXT "${INSTALL_REGISTRY_KEY}" InstallLocation
      ${if} $R0 != ""
      ${andIf} "$INSTDIR" == "$R0\${APP_FILENAME}"
        ${if} ${FileExists} "$R0\${APP_EXECUTABLE_FILENAME}"
        ${orIf} ${FileExists} "$R0\DT Office.exe"
        ${orIf} ${FileExists} "$R0\GenOffice.exe"
        ${orIf} ${FileExists} "$R0\${UNINSTALL_FILENAME}"
        ${orIf} ${FileExists} "$R0\Uninstall DT Office.exe"
        ${orIf} ${FileExists} "$R0\Uninstall GenOffice.exe"
          StrCpy $INSTDIR "$R0"
          StrCpy $appExe "$INSTDIR\${APP_EXECUTABLE_FILENAME}"
        ${endIf}
      ${endIf}
    ${endIf}
  !endif

  !insertmacro GenOfficeStopAppBinary "${APP_EXECUTABLE_FILENAME}" "Primary"
  ; Close the earlier executables when upgrading in-place across the rename.
  ${if} ${FileExists} "$INSTDIR\DT Office.exe"
    !insertmacro GenOfficeStopAppBinary "DT Office.exe" "Previous"
  ${endIf}
  ${if} ${FileExists} "$INSTDIR\GenOffice.exe"
    !insertmacro GenOfficeStopAppBinary "GenOffice.exe" "Legacy"
  ${endIf}
  ; the stock macro closed every process under $INSTDIR; a killed app can
  ; orphan its helpers, which keep their binaries locked
  !insertmacro GenOfficeKillHelper "xlsx-sidecar.exe"
  !insertmacro GenOfficeKillHelper "win-ocr.exe"
  ${nsProcess::Unload}
!macroend

!define GENOFFICE_PATH_MAX 7900

; Scope templates to our ProgIDs (electron-builder uses fileAssociations.name).
; A shared .ext\ShellNew would overwrite Office/WPS templates. OOXML files
; must be copied from valid packages, never created with NullFile.
!macro GenOfficeRegisterShellNew EXT PROGID
  WriteRegStr SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}\ShellNew" "FileName" "$INSTDIR\resources\shell-new\blank.${EXT}"
!macroend

!macro GenOfficeUnregisterShellNew EXT PROGID
  ; Only remove our own registration, including when uninstalling for an update.
  ReadRegStr $0 SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}\ShellNew" "FileName"
  ${If} $0 == "$INSTDIR\resources\shell-new\blank.${EXT}"
    DeleteRegKey SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}\ShellNew"
    DeleteRegKey /ifempty SHELL_CONTEXT "Software\Classes\.${EXT}\${PROGID}"
  ${EndIf}
!macroend

!macro GenOfficeRemoveShortcutIfExists LINK_PATH
  ${if} ${FileExists} "${LINK_PATH}"
    WinShell::UninstShortcut "${LINK_PATH}"
    Delete "${LINK_PATH}"
  ${endIf}
!macroend

!macro GenOfficeRefreshShortcuts
  SetOutPath "$INSTDIR"

  !ifndef DO_NOT_CREATE_START_MENU_SHORTCUT
    !insertmacro createMenuDirectory
    ${if} $oldStartMenuLink != ""
    ${andIf} $oldStartMenuLink != $newStartMenuLink
      !insertmacro GenOfficeRemoveShortcutIfExists "$oldStartMenuLink"
    ${endIf}
    !insertmacro GenOfficeRemoveShortcutIfExists "$SMPROGRAMS\DT Office.lnk"
    ${if} "$SMPROGRAMS\GenOffice.lnk" != $newStartMenuLink
      !insertmacro GenOfficeRemoveShortcutIfExists "$SMPROGRAMS\GenOffice.lnk"
    ${endIf}
    !insertmacro GenOfficeRemoveShortcutIfExists "$SMPROGRAMS\GenOffice\GenOffice.lnk"
    RMDir "$SMPROGRAMS\GenOffice"

    ; Always rewrite the Start Menu shortcut in-place so target, working dir,
    ; AUMI, and embedded icon stay pinned to the new binary on every update.
    CreateShortCut "$newStartMenuLink" "$appExe" "" "$appExe" 0 "" "" "${APP_DESCRIPTION}"
    ClearErrors
    WinShell::SetLnkAUMI "$newStartMenuLink" "${APP_ID}"
    !insertmacro cleanupOldMenuDirectory
  !endif

  !ifndef DO_NOT_CREATE_DESKTOP_SHORTCUT
    ${ifNot} ${isNoDesktopShortcut}
      StrCpy $R2 "0"
      ${ifNot} ${isUpdated}
        StrCpy $R2 "1"
      ${elseif} ${FileExists} "$newDesktopLink"
        StrCpy $R2 "1"
      ${elseif} $oldDesktopLink != ""
      ${andIf} ${FileExists} "$oldDesktopLink"
        StrCpy $R2 "1"
      ${elseif} ${FileExists} "$DESKTOP\DT Office.lnk"
        StrCpy $R2 "1"
      ${elseif} ${FileExists} "$DESKTOP\GenOffice.lnk"
        StrCpy $R2 "1"
      ${endIf}

      ${if} $oldDesktopLink != ""
      ${andIf} $oldDesktopLink != $newDesktopLink
        !insertmacro GenOfficeRemoveShortcutIfExists "$oldDesktopLink"
      ${endIf}
      !insertmacro GenOfficeRemoveShortcutIfExists "$DESKTOP\DT Office.lnk"
      ${if} "$DESKTOP\GenOffice.lnk" != $newDesktopLink
        !insertmacro GenOfficeRemoveShortcutIfExists "$DESKTOP\GenOffice.lnk"
      ${endIf}

      ${if} $R2 == "1"
        CreateShortCut "$newDesktopLink" "$appExe" "" "$appExe" 0 "" "" "${APP_DESCRIPTION}"
        ClearErrors
        WinShell::SetLnkAUMI "$newDesktopLink" "${APP_ID}"
      ${endIf}
    ${endIf}
  !endif

  ; When switching from a per-user install to a per-machine install, clean up
  ; leftover per-user shortcuts so Desktop and Start Menu never show duplicates.
  ${if} $installMode == "all"
    SetShellVarContext current
    !insertmacro GenOfficeRemoveShortcutIfExists "$DESKTOP\${SHORTCUT_NAME}.lnk"
    !insertmacro GenOfficeRemoveShortcutIfExists "$DESKTOP\GenOffice.lnk"
    !insertmacro GenOfficeRemoveShortcutIfExists "$SMPROGRAMS\${SHORTCUT_NAME}.lnk"
    !insertmacro GenOfficeRemoveShortcutIfExists "$SMPROGRAMS\GenOffice.lnk"
    !insertmacro GenOfficeRemoveShortcutIfExists "$SMPROGRAMS\GenOffice\GenOffice.lnk"
    RMDir "$SMPROGRAMS\GenOffice"
    SetShellVarContext all
  ${endIf}

  ; Invalidate Explorer's cached exe/shortcut icons immediately after replacement.
  System::Call 'shell32::SHChangeNotify(i 0x00002000, i 0x0005, w "$appExe", p 0)'
  ${if} ${FileExists} "$newDesktopLink"
    System::Call 'shell32::SHChangeNotify(i 0x00002000, i 0x0005, w "$newDesktopLink", p 0)'
  ${endIf}
  ${if} ${FileExists} "$newStartMenuLink"
    System::Call 'shell32::SHChangeNotify(i 0x00002000, i 0x0005, w "$newStartMenuLink", p 0)'
  ${endIf}
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
  ${if} ${FileExists} "$SYSDIR\ie4uinit.exe"
    System::Call 'shell32::ShellExecuteW(p 0, w "open", w "$SYSDIR\ie4uinit.exe", w "-show", p 0, i 0)'
  ${endIf}
!macroend

!macro customInstall
  Push "$INSTDIR\resources\cli"
  Call GenOfficeAddToUserPath
  !insertmacro GenOfficeRegisterShellNew "docx" "Word Document"
  !insertmacro GenOfficeRegisterShellNew "xlsx" "Excel Workbook"
  !insertmacro GenOfficeRegisterShellNew "pptx" "PowerPoint Presentation"
  !insertmacro UPDATEFILEASSOC
  !insertmacro GenOfficeRefreshShortcuts
!macroend

!macro customUnInstall
  Push "$INSTDIR\resources\cli"
  Call un.GenOfficeRemoveFromUserPath
  Push $0
  !insertmacro GenOfficeUnregisterShellNew "docx" "Word Document"
  !insertmacro GenOfficeUnregisterShellNew "xlsx" "Excel Workbook"
  !insertmacro GenOfficeUnregisterShellNew "pptx" "PowerPoint Presentation"
  Pop $0
  !insertmacro UPDATEFILEASSOC
!macroend

!ifndef BUILD_UNINSTALLER
${StrStr}

Function GenOfficeAddToUserPath
  Exch $0 ; directory
  Push $1
  Push $2
  Push $3
  ReadRegStr $1 HKCU "Environment" "Path"
  StrLen $2 $1
  ; leave an already oversized PATH alone rather than truncate it
  IntCmp $2 ${GENOFFICE_PATH_MAX} done 0 done
  ${StrStr} $3 ";$1;" ";$0;"
  StrCmp $3 "" 0 done
  StrCmp $1 "" 0 +3
    StrCpy $1 "$0"
    Goto write
  StrCpy $1 "$1;$0"
write:
  WriteRegExpandStr HKCU "Environment" "Path" $1
  SendMessage ${HWND_BROADCAST} ${WM_WININICHANGE} 0 "STR:Environment" /TIMEOUT=5000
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

Function un.GenOfficeRemoveFromUserPath
  Exch $0 ; directory
  Push $1
  Push $2
  ReadRegStr $1 HKCU "Environment" "Path"
  StrCmp $1 "" done
  ${UnStrStr} $2 ";$1;" ";$0;"
  StrCmp $2 "" done
  StrCpy $1 ";$1;"
  ${UnStrRep} $1 $1 ";$0;" ";"
  ; strip the sentinels added above
  StrCpy $1 $1 -1
  StrCpy $1 $1 "" 1
  WriteRegExpandStr HKCU "Environment" "Path" $1
  SendMessage ${HWND_BROADCAST} ${WM_WININICHANGE} 0 "STR:Environment" /TIMEOUT=5000
done:
  Pop $2
  Pop $1
  Pop $0
FunctionEnd
!endif
