# BEE-SCHMIEDE E-Rechnung für Outlook Classic unter Windows

[BEE-SCHMIEDE](https://bee-schmiede.de) · Rechnungen anzeigen, prüfen und lokal verarbeiten.

**Prüfkandidat, nicht freigegeben.** Vor Weitergabe die [Windows-Abnahme](../../docs/OUTLOOK-TESTCHECKLISTE.md)
durchführen. Dieses Programm archiviert nicht; Originalanhänge unverändert separat aufbewahren.

## Installieren

1. Windows mit **Outlook Classic** (x86 oder x64), .NET Framework 4.8 und Microsoft
   Edge WebView2 Runtime. Neues Outlook, Web und ARM64-Outlook werden nicht
   unterstützt. Es werden keine Microsoft-Komponenten ungefragt nachinstalliert.
2. Die einzelne Datei **viewer-1.3.0-setup.exe** und die zugehörige SHA-256-Prüfsumme
   aus vertrauenswürdiger Quelle beziehen. Der Prüfkandidat ist unsigniert.
   Die Prüfsumme ist kein Herausgebernachweis. Windows-/Office-Schutz nicht umgehen.
3. Outlook schließen, Setup doppelklicken und dem deutschen Assistenten folgen.
   Setup erkennt Classic und wählt die passende Bitness. Keine manuelle ZIP-Entpackung,
   kein Konto und kein Lizenzschlüssel. Alte italienische Vorschau bei Konflikt
   zuerst mit deren Original-Setup entfernen.
4. Outlook starten. In der Testmail **E-Rechnungen → Rechnung anzeigen** öffnen.

## Benutzen

- XRechnung UBL/CII und verbreitete ZUGFeRD-/Factur-X-PDFs lokal anzeigen und drucken.
  Bei hybriden Rechnungen „Original-PDF gegenüberstellen“ wählen. Links steht
  das Original seitenweise als Bild (auch bei Scans ohne PDF-Text), rechts die
  strukturierten Rechnungsdaten. „Zurück“ und „Weiter“ wechseln die PDF-Seite,
  „Vorherige Rechnung“ und „Nächste Rechnung“ den Rechnungsanhang.
  Keine automatische Aussage zur Übereinstimmung. Wenn die Bildvorschau nicht
  möglich ist, lässt sich das Original nach Bestätigung separat öffnen.
- „Original speichern“ speichert unveränderte Bytes der ausgewählten Rechnung.
  Bestehende Zieldateien werden nicht überschrieben; keine Archivierung.
- „Rechnung prüfen“ ist eine **optionale** Offline-Regelprüfung; siehe
  [Validierung](VALIDIERUNG-DE.md). Ohne lokal eingerichtete Prüfwerkzeuge bleibt
  das Ergebnis „technisch nicht prüfbar“. Die Rechnungsanzeige funktioniert weiter.
  Der Bericht zeigt die aus dem Rechnungs-XML entnommenen Basisinformationen und nur die vom Prüfwerkzeug gemeldeten Befunde. **Als PDF drucken …** verwendet ausschließlich **Microsoft Print to PDF**; Windows fragt nach dem Speicherort. Fehlt der PDF-Drucker, **Prüfbericht speichern …** für TXT nutzen. Der Viewer sendet keine Datei. Vor manueller Weitergabe den Inhalt auf vertrauliche Rechnungsdaten prüfen.
- „Nach Updates suchen“ ruft nur auf ausdrückliche Benutzeraktion öffentliche GitHub-Release-Metadaten ab.
  Es finden keine automatischen Hintergrundabfragen statt. Heruntergeladene Updates werden per SHA-256 geprüft.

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

## Prüfstatus und Prüfvermerk in Outlook

Im Hauptfenster von Outlook Classic und in geöffneten E-Mails gibt es den
eigenen Reiter **E-Rechnungen** mit **Rechnung anzeigen**, **Rechnung prüfen**,
Prüfstatus, Vermerk, Kurzanleitung und Versionsinfo.
„Gültig“ bedeutet ausschließlich, dass mindestens ein direkter Anhang dieses
unveränderten Nachrichtenstands mit den eingerichteten Regeln erfolgreich
geprüft wurde. Nur öffnen oder die Endung erkennen ist keine Validierung.
Mit **Rechnung prüfen** starten Sie bei einem eindeutigen Einzelanhang
direkt die lokale formale Prüfung. Bei mehreren Anhängen wählen Sie im
Viewer die gewünschte Rechnung und klicken dort erneut auf **Rechnung
prüfen**. Dort lässt sich der Bericht auch lesen und speichern. Ohne Klick
wird keine eingehende Mail geprüft. Das
Menüband zeigt keine dauerhaft gespeicherten Prüfungen: lokaler Arbeitsspeicher
für bis zu 30 Minuten, kein Upload und keine Änderung der Nachricht allein fürs
Anzeigen. Bei fehlender eindeutiger Nachrichtenrevision bleibt der Status
„noch nicht geprüft“ statt ein möglicherweise veraltetes Ergebnis anzuzeigen.

Nur wenn für genau einen direkten Rechnungsanhang ein Ergebnis vorliegt,
können Sie bewusst **Vermerk in E-Mail schreiben** auswählen. Das ändert
nach Bestätigung den gespeicherten Text einer gewöhnlichen, dafür
bearbeitbaren, ungeschützten **Nur-Text-Mail**. Der bisherige Text und die
Anhänge werden nicht absichtlich verändert; der Vermerk wird vorangestellt,
nicht erneut hinzugefügt und nicht gesendet. Outlook kann die Mail mit dem
Postfach synchronisieren. Bei HTML/RTF oder geschützten Nachrichten ist das
Schreiben gesperrt. **Vermerk kopieren** ist dann die Alternative (kein
Bearbeiten der Originalmail). Der Vermerk ist kein Nachweis zur Echtheit,
Zahlung oder rechtlichen Freigabe. Die Anzeige sitzt im Menüband, nicht im
eingebauten Lesebereich direkt über dem Betreff.


## Bewusst manuelle Verarbeitung

Die erste öffentliche Version verarbeitet keine Anhänge beim Maileingang,
beim Öffnen oder beim bloßen Auswählen einer E-Mail. Die Anzeige liest den
Anhang erst nach „Rechnung anzeigen“. Validierung läuft ausschließlich nach
„Rechnung prüfen“. Beim Wechsel der E-Mail zeigt das Menüband nur bereits
vorhandene Ergebnisse für dieselbe Mailversion und Anlage. Keine automatische
Änderung von E-Mails. Berichte werden lokal erstellt und nur auf ausdrückliche
Aktion exportiert. Auch eine erfolgreiche E-Rechnungsvalidierung ersetzt
keine Prüfung auf Schadsoftware (Virenscan). Automatische Eingangsprüfung
ist für das erste Release ausgeschlossen (#38).
