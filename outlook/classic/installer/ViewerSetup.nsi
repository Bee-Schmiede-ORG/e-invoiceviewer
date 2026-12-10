Unicode true
!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "x64.nsh"
!ifndef PAYLOAD
  !error "PAYLOAD must point to the unpacked viewer distribution"
!endif
!ifndef VERSION
  !error "VERSION is required"
!endif
!ifndef OUTPUT
  !error "OUTPUT is required"
!endif

Name "BEE-SCHMIEDE E-Rechnung"
OutFile "${OUTPUT}"
InstallDir "$LOCALAPPDATA\BeeSchmiede\EInvoiceViewer\Einrichtung"
RequestExecutionLevel user
SetCompressor /SOLID zlib
ShowInstDetails show
ShowUninstDetails show
VIProductVersion "${VERSION}.0"
VIAddVersionKey /LANG=1031 "ProductName" "BEE-SCHMIEDE E-Rechnung"
VIAddVersionKey /LANG=1031 "CompanyName" "BEE-SCHMIEDE"
VIAddVersionKey /LANG=1031 "FileDescription" "Kostenloser E-Rechnungsviewer für Microsoft Outlook"
VIAddVersionKey /LANG=1031 "FileVersion" "${VERSION}"
VIAddVersionKey /LANG=1031 "LegalCopyright" "Offene Software; Lizenzen im installierten Paket"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "German"

!define UNKEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\BeeSchmiedeEInvoiceViewer"
Var NativeSetup
Var Detection

Section "Outlook-Viewer"
  SetShellVarContext current
  SetRegView 32
  ClearErrors
  ReadRegDWORD $0 HKLM "SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" "Release"
  ${If} ${Errors}
  ${OrIf} $0 < 528040
    MessageBox MB_ICONSTOP "Microsoft .NET Framework 4.8 fehlt. Bitte zuerst die offizielle Microsoft-Runtime installieren." /SD IDOK
    SetErrorLevel 1
    Abort
  ${EndIf}

  InitPluginsDir
  SetOutPath "$PLUGINSDIR"
  File /oname=OutlookProbe.exe "${PAYLOAD}/x86/OutlookSetup.exe"
  ClearErrors
  ExecWait '"$PLUGINSDIR\OutlookProbe.exe" --probe "$PLUGINSDIR\classic.txt"' $0
  ${If} ${Errors}
    StrCpy $0 1
  ${EndIf}
  ${If} $0 == 32
    SetOutPath "$PLUGINSDIR\x86"
    File /r "${PAYLOAD}/x86/*"
    StrCpy $NativeSetup "$PLUGINSDIR\x86\OutlookSetup.exe"
  ${ElseIf} $0 == 64
    SetOutPath "$PLUGINSDIR\x64"
    File /r "${PAYLOAD}/x64/*"
    StrCpy $NativeSetup "$PLUGINSDIR\x64\OutlookSetup.exe"
  ${Else}
    MessageBox MB_ICONSTOP "Kein eindeutig unterstütztes Outlook Classic gefunden. Neues Outlook und ARM64-Outlook werden nicht unterstützt." /SD IDOK
    SetErrorLevel 2
    Abort
  ${EndIf}
  ClearErrors
  FileOpen $1 "$PLUGINSDIR\classic.txt" r
  ${IfNot} ${Errors}
    FileRead $1 $Detection
    FileClose $1
    DetailPrint "Erkannt: $Detection"
  ${EndIf}

  ClearErrors
  ExecWait '"$NativeSetup" --install' $0
  ${If} ${Errors}
  ${OrIf} $0 != 0
    MessageBox MB_ICONSTOP "Die Einrichtung ist fehlgeschlagen. Outlook schließen und die Voraussetzungen prüfen. E-Mails wurden nicht verändert." /SD IDOK
    SetErrorLevel 3
    Abort
  ${EndIf}
  SetOutPath "$INSTDIR"
  CopyFiles /SILENT "$NativeSetup" "$INSTDIR\OutlookSetup.exe"
  WriteUninstaller "$INSTDIR\Deinstallieren.exe"
  WriteRegStr HKCU "${UNKEY}" "DisplayName" "BEE-SCHMIEDE E-Rechnung"
  WriteRegStr HKCU "${UNKEY}" "DisplayVersion" "${VERSION}"
  WriteRegStr HKCU "${UNKEY}" "Publisher" "BEE-SCHMIEDE"
  WriteRegStr HKCU "${UNKEY}" "URLInfoAbout" "https://bee-schmiede.de"
  WriteRegStr HKCU "${UNKEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "${UNKEY}" "UninstallString" '"$INSTDIR\Deinstallieren.exe"'
  WriteRegDWORD HKCU "${UNKEY}" "NoModify" 1
  WriteRegDWORD HKCU "${UNKEY}" "NoRepair" 1
  CreateShortCut "$SMPROGRAMS\BEE-SCHMIEDE Outlook-Einrichtung.lnk" "$INSTDIR\OutlookSetup.exe" "--manage"
SectionEnd

Section "Uninstall"
  SetShellVarContext current
  SetRegView 32
  ClearErrors
  ExecWait '"$INSTDIR\OutlookSetup.exe" --remove-all' $0
  ${If} ${Errors}
  ${OrIf} $0 != 0
    MessageBox MB_ICONSTOP "Integration konnte nicht entfernt werden. Bitte Outlook schließen und erneut versuchen." /SD IDOK
    SetErrorLevel 4
    Abort
  ${EndIf}
  DeleteRegKey HKCU "${UNKEY}"
  Delete "$SMPROGRAMS\BEE-SCHMIEDE Outlook-Einrichtung.lnk"
  Delete "$INSTDIR\OutlookSetup.exe"
  Delete "$INSTDIR\Deinstallieren.exe"
  RMDir "$INSTDIR"
SectionEnd
