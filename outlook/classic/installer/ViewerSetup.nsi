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
SetCompressor /SOLID lzma
ShowInstDetails show
ShowUninstDetails show
VIProductVersion "${VERSION}.0"
VIAddVersionKey /LANG=1031 "ProductName" "BEE-SCHMIEDE E-Rechnung"
VIAddVersionKey /LANG=1031 "CompanyName" "BEE-SCHMIEDE"
VIAddVersionKey /LANG=1031 "FileDescription" "Kostenloser E-Rechnungsviewer für Microsoft Outlook"
VIAddVersionKey /LANG=1031 "FileVersion" "${VERSION}"
VIAddVersionKey /LANG=1031 "LegalCopyright" "Offene Software; Lizenzen im installierten Paket"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_COMPONENTS
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "German"

!define UNKEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\BeeSchmiedeEInvoiceViewer"
Var NativeSetup
Var Detection

Section "Outlook-Viewer (Pflicht)" SecViewer
  SectionIn RO
  SetShellVarContext current
  SetRegView 32
  InitPluginsDir
  SetOutPath "$PLUGINSDIR"
  File "EnsureDependencies.ps1"
  DetailPrint "Prüfe Windows-Voraussetzungen (.NET 4.8 und WebView2)..."
  ClearErrors
  nsExec::ExecToLog '"$SYSDIR\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "$PLUGINSDIR\EnsureDependencies.ps1" -Mode runtime'
  Pop $0
  ${If} ${Errors}
  ${OrIf} $0 != 0
    MessageBox MB_ICONSTOP "Erforderliche Windows-Komponenten (.NET Framework 4.8 oder WebView2 Runtime) fehlen auf diesem System. Das Offline-Setup lädt keine Systemkomponenten aus dem Internet nach." /SD IDOK
    SetErrorLevel 1
    Abort
  ${EndIf}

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

Section "Lokale Rechnungsprüfung (Private Java-21-JRE, KoSIT, veraPDF, ZUGFeRD)" SecValidation
  DetailPrint "Installiere private Java-21-Laufzeit, KoSIT, veraPDF und Regelwerke (offline)..."
  SetOutPath "$LOCALAPPDATA\BeeSchmiede\EInvoiceViewer\Validation"
  File /r "${PAYLOAD}/Validation/*"
  DetailPrint "Verifiziere Offline-Prüfwerkzeuge..."
  ClearErrors
  nsExec::ExecToLog '"$SYSDIR\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "$PLUGINSDIR\EnsureDependencies.ps1" -Mode validation'
  Pop $0
  ${If} ${Errors}
  ${OrIf} $0 != 0
    MessageBox MB_ICONEXCLAMATION "Die optionalen Prüfwerkzeuge (Private JRE 21 / KoSIT / veraPDF) konnten nicht vollständig verifiziert werden. Der Rechnungsviewer funktioniert trotzdem normal." /SD IDOK
  ${EndIf}
SectionEnd

!insertmacro MUI_FUNCTION_DESCRIPTION_BEGIN
  !insertmacro MUI_DESCRIPTION_TEXT ${SecViewer} "Installiert das Outlook-Add-in und den E-Rechnungsviewer inklusive Offline-Prüfung von .NET 4.8 und WebView2."
  !insertmacro MUI_DESCRIPTION_TEXT ${SecValidation} "Installiert die private Java-21-Laufzeit, KoSIT Validator 1.6.3, XRechnung 2026-08-31, veraPDF 1.30.4 und ZUGFeRD 2.5.2 vollständig offline."
!insertmacro MUI_FUNCTION_DESCRIPTION_END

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
