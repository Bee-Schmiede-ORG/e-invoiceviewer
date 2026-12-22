Unicode true
!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "x64.nsh"
!ifdef NSIS_WIN32_MAKENSIS
  !define SEP "\"
!else
  !define SEP "/"
!endif
!ifndef PAYLOAD
  !error "PAYLOAD must point to the unpacked viewer distribution"
!endif
!ifndef VERSION
  !error "VERSION is required"
!endif
!ifndef OUTPUT
  !error "OUTPUT is required"
!endif

Name "Belegvisier"
OutFile "${OUTPUT}"
InstallDir "$LOCALAPPDATA\BeeSchmiede\EInvoiceViewer\Einrichtung"
RequestExecutionLevel user
SetCompressor /SOLID lzma
ShowInstDetails show
ShowUninstDetails show
VIProductVersion "${VERSION}.0"
VIAddVersionKey /LANG=1031 "ProductName" "Belegvisier"
VIAddVersionKey /LANG=1031 "CompanyName" "BEE-SCHMIEDE"
VIAddVersionKey /LANG=1031 "FileDescription" "E-Rechnungen direkt in Outlook anzeigen, verstehen und validieren."
VIAddVersionKey /LANG=1031 "FileVersion" "${VERSION}"
VIAddVersionKey /LANG=1031 "LegalCopyright" "Offene Software; Lizenzen im installierten Paket"

!define MUI_ICON "${__FILEDIR__}${SEP}..${SEP}artwork${SEP}belegvisier.ico"
!define MUI_UNICON "${__FILEDIR__}${SEP}..${SEP}artwork${SEP}belegvisier.ico"
!define MUI_WELCOMEPAGE_TITLE "Belegvisier"
!define MUI_WELCOMEPAGE_TEXT "E-Rechnungen im Blick.$\r$\nE-Rechnungen direkt in Outlook anzeigen, verstehen und validieren.$\r$\n$\r$\nDieses Offline-Setup richtet den Viewer für Outlook Classic ein. Bitte schließen Sie Outlook vor der Installation."
!define MUI_FINISHPAGE_TITLE "Einrichtung abgeschlossen"
!define MUI_FINISHPAGE_TEXT "Öffnen Sie Outlook Classic und wählen Sie in einer E-Mail den Reiter Belegvisier. Im Startmenü finden Sie die BEE-SCHMIEDE Outlook-Einrichtung."
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_COMPONENTS
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!define MUI_UNCONFIRMPAGE_TEXT_TOP "Die Outlook-Integration wird entfernt. Mails, Anhänge, Einstellungen und lokale Paketkopien bleiben erhalten."
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "German"

!define UNKEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\BeeSchmiedeEInvoiceViewer"
Var NativeSetup
Var Detection
Var OutlookBitness
Var ActiveDir

Section "Outlook-Viewer (Pflicht)" SecViewer
  SectionIn RO
  SetShellVarContext current
  SetRegView 32
  InitPluginsDir
  SetOutPath "$PLUGINSDIR"
  DetailPrint "Prüfe Windows-Voraussetzungen (.NET Framework 4.8 und WebView2)..."
  ReadRegDWORD $0 HKLM "SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" "Release"
  ${If} $0 < 528040
    MessageBox MB_ICONSTOP "Microsoft .NET Framework 4.8 fehlt. Das Offline-Setup lädt keine Systemkomponenten nach." /SD IDOK
    SetErrorLevel 1
    Abort
  ${EndIf}
  ; WebView2 is checked using its documented loader by OutlookSetup.exe before registering.

  File /oname=OutlookProbe.exe "${PAYLOAD}${SEP}x86${SEP}OutlookSetup.exe"
  ClearErrors
  ExecWait '"$PLUGINSDIR\OutlookProbe.exe" --probe "$PLUGINSDIR\classic.txt"' $0
  ${If} ${Errors}
    StrCpy $0 1
  ${EndIf}
  ${If} $0 == 32
    StrCpy $OutlookBitness "32"
    SetOutPath "$PLUGINSDIR\x86"
    File /r "${PAYLOAD}${SEP}x86${SEP}*"
    StrCpy $NativeSetup "$PLUGINSDIR\x86\OutlookSetup.exe"
  ${ElseIf} $0 == 64
    StrCpy $OutlookBitness "64"
    SetOutPath "$PLUGINSDIR\x64"
    File /r "${PAYLOAD}${SEP}x64${SEP}*"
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
  ClearErrors
  CopyFiles /SILENT "$NativeSetup" "$INSTDIR\OutlookSetup.exe"
  IfErrors maintenance_failed
  WriteUninstaller "$INSTDIR\Deinstallieren.exe"
  IfErrors maintenance_failed
  WriteRegStr HKCU "${UNKEY}" "DisplayName" "Belegvisier"
  IfErrors maintenance_failed
  WriteRegStr HKCU "${UNKEY}" "DisplayIcon" "$INSTDIR\OutlookSetup.exe,0"
  IfErrors maintenance_failed
  WriteRegStr HKCU "${UNKEY}" "DisplayVersion" "${VERSION}"
  IfErrors maintenance_failed
  WriteRegStr HKCU "${UNKEY}" "Publisher" "BEE-SCHMIEDE"
  IfErrors maintenance_failed
  WriteRegStr HKCU "${UNKEY}" "URLInfoAbout" "https://bee-schmiede.de"
  IfErrors maintenance_failed
  WriteRegStr HKCU "${UNKEY}" "InstallLocation" "$INSTDIR"
  IfErrors maintenance_failed
  WriteRegStr HKCU "${UNKEY}" "UninstallString" '"$INSTDIR\Deinstallieren.exe"'
  IfErrors maintenance_failed
  WriteRegDWORD HKCU "${UNKEY}" "NoModify" 1
  IfErrors maintenance_failed
  WriteRegDWORD HKCU "${UNKEY}" "NoRepair" 1
  IfErrors maintenance_failed
  CreateShortCut "$SMPROGRAMS\BEE-SCHMIEDE Outlook-Einrichtung.lnk" "$INSTDIR\OutlookSetup.exe" "--manage"
  IfErrors maintenance_failed
  StrCpy $ActiveDir ""
  ${If} $OutlookBitness == "64"
    SetRegView 64
    ReadRegStr $ActiveDir HKCU "Software\BeeSchmiede\EInvoiceViewer\Installation64" "Current"
    SetRegView 32
  ${Else}
    ReadRegStr $ActiveDir HKCU "Software\BeeSchmiede\EInvoiceViewer\Installation32" "Current"
  ${EndIf}
  ${If} $ActiveDir != ""
  ${AndIf} ${FileExists} "$ActiveDir\OutlookPreview.exe"
    SetOutPath "$ActiveDir"
    CreateShortCut "$SMPROGRAMS\Belegvisier.lnk" "$ActiveDir\OutlookPreview.exe" "" "$ActiveDir\OutlookPreview.exe" 0
    SetOutPath "$INSTDIR"
  ${EndIf}
  Goto maintenance_done
maintenance_failed:
  MessageBox MB_ICONSTOP "Das Outlook-Add-in wurde eingerichtet, aber die Windows-Wartung konnte nicht vollständig registriert werden. Bitte Outlook geschlossen lassen, den lokalen Installationsordner prüfen und das Setup erneut ausführen." /SD IDOK
  SetErrorLevel 5
  Abort
maintenance_done:
SectionEnd

Section "Lokale Rechnungsprüfung (Private Java-21-JRE, KoSIT, veraPDF, ZUGFeRD)" SecValidation
  DetailPrint "Installiere private Java-21-Laufzeit, KoSIT, veraPDF und Regelwerke (offline)..."
  SetOutPath "$LOCALAPPDATA\BeeSchmiede\EInvoiceViewer\Validation-${VERSION}"
  File /r "${PAYLOAD}${SEP}Validation${SEP}*"
  DetailPrint "Verifiziere Offline-Prüfwerkzeuge..."
  ClearErrors
  ExecWait '"$NativeSetup" --verify-validation' $0
  ${If} ${Errors}
  ${OrIf} $0 != 0
    MessageBox MB_ICONEXCLAMATION "Die optionalen Prüfwerkzeuge (Private JRE 21 / KoSIT / veraPDF) konnten nicht vollständig verifiziert werden. Belegvisier kann Rechnungen weiterhin anzeigen." /SD IDOK
  ${EndIf}
SectionEnd

!insertmacro MUI_FUNCTION_DESCRIPTION_BEGIN
  !insertmacro MUI_DESCRIPTION_TEXT ${SecViewer} "Installiert Belegvisier inklusive Offline-Prüfung von .NET 4.8 und WebView2."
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
  Delete "$SMPROGRAMS\Belegvisier.lnk"
  Delete "$SMPROGRAMS\BEE-SCHMIEDE Outlook-Einrichtung.lnk"
  Delete "$INSTDIR\OutlookSetup.exe"
  Delete "$INSTDIR\Deinstallieren.exe"
  RMDir "$INSTDIR"
SectionEnd
