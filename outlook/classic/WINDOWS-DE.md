# E-Rechnungsviewer für Outlook Classic unter Windows

**Prüfkandidat, nicht freigegeben.** Vor Weitergabe die [Windows-Abnahme](../../docs/OUTLOOK-TESTCHECKLISTE.md)
durchführen. Dieses Programm archiviert nicht; Originalanhänge unverändert separat aufbewahren.

## Installieren

1. Windows mit **Outlook Classic** (x86 oder x64), .NET Framework 4.8 und Microsoft
   Edge WebView2 Runtime. Neues Outlook, Web und ARM64-Outlook werden nicht
   unterstützt. Es werden keine Microsoft-Komponenten ungefragt nachinstalliert.
2. Die einzelne Datei **viewer-1.1.0-setup.exe** und die zugehörige SHA-256-Prüfsumme
   aus vertrauenswürdiger Quelle beziehen. Der Prüfkandidat ist unsigniert.
   Die Prüfsumme ist kein Herausgebernachweis. Windows-/Office-Schutz nicht umgehen.
3. Outlook schließen, Setup doppelklicken und dem deutschen Assistenten folgen.
   Setup erkennt Classic und wählt die passende Bitness. Keine manuelle ZIP-Entpackung,
   kein Konto und kein Lizenzschlüssel. Alte italienische Vorschau bei Konflikt
   zuerst mit deren Original-Setup entfernen.
4. Outlook starten. In der Testmail **E-Rechnungen → Rechnung anzeigen** öffnen.

## Benutzen

- XRechnung UBL/CII und verbreitete ZUGFeRD-/Factur-X-PDFs lokal anzeigen und drucken.
  Bei hybriden Rechnungen werden strukturierte Daten angezeigt; PDF-Text mit
  „PDF-Text gegenüberstellen“ vergleichen. Für Layout/Scans das PDF separat
  nach Bestätigung öffnen. Keine automatische Aussage zur Übereinstimmung.
- „Original speichern“ speichert unveränderte Bytes der ausgewählten Rechnung.
  Bestehende Zieldateien werden nicht überschrieben; keine Archivierung.
- „Rechnung prüfen“ ist eine **optionale** Offline-Regelprüfung; siehe
  [Validierung](VALIDIERUNG-DE.md). Ohne lokal eingerichtete Prüfwerkzeuge bleibt
  das Ergebnis „technisch nicht prüfbar“. Die Rechnungsanzeige funktioniert weiter.
  Der Bericht zeigt die aus dem Rechnungs-XML entnommenen Basisinformationen und nur die vom Prüfwerkzeug gemeldeten Befunde. **Als PDF drucken …** verwendet ausschließlich **Microsoft Print to PDF**; Windows fragt nach dem Speicherort. Fehlt der PDF-Drucker, **Prüfbericht speichern …** für TXT nutzen. Der Viewer sendet keine Datei. Vor manueller Weitergabe den Inhalt auf vertrauliche Rechnungsdaten prüfen.
- „Nach Updates suchen“ ruft nur öffentliche GitHub-Release-Metadaten ab.
  Hintergrundabfrage ist standardmäßig aus. Selbst herunterladen und bewusst
  installieren; kein automatischer Download oder Programmstart.

## Aktualisieren, zurückfallen, entfernen

- Outlook schließen, neue Setup-Datei ausführen. Die bisherige Paketkopie bleibt
  als Rückfall erhalten; keine Änderung von Mails, Anhängen oder Einstellungen.
- Im Startmenü **BEE-SCHMIEDE Outlook-Einrichtung** öffnen und „Vorherige Version
  wiederherstellen“ wählen. „Diagnose anzeigen“ hilft bei Startproblemen.
- Unter **Windows → Installierte Apps** deinstallieren. Outlook schließen.
  Entfernung löscht nur die eigene Integration und den Setup-Eintrag, keine Mails.
  Aufbewahrte Paketkopien können nach erfolgreicher Abnahme separat entfernt werden.
  Nach Wechsel der Office-Bitness zuerst die bisherige Integration deinstallieren.
- Startfehler: Outlook schließen und Integration entfernen. Keine Office-Blockliste
  umgehen und das Add-in nicht zwangsweise reaktivieren.

## Entwicklung

Windows baut und testet über `python outlook/classic/scripts/build.py`.
Das versionierte ZIP ist ein Entwicklungsartefakt. Der CI-Folgejob erstellt mit
[NSIS](https://nsis.sourceforge.io/License) (zlib-Kompression, keine Endnutzerlizenz)
eine einzelne Setup-EXE und SHA-256. Der Installerbau benutzt vorab das geprüfte
Windows-ZIP und verifiziert die enthaltenen PE-Architekturen. Nur CI-Artefakt, kein
GitHub Release, kein Auto-Merge. Auslieferungsfreigabe und Herausgebersignatur
separat entscheiden; die native CI startet Outlook Classic nicht.
