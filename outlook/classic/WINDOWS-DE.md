# Belegvisier für Outlook Classic unter Windows

[BEE-SCHMIEDE](https://bee-schmiede.de) · E-Rechnungen im Blick.

**Öffentlich verfügbar: Belegvisier 1.5.1.** E-Rechnungsviewer 1.5.0 bleibt der historische Rückfallstand. Dieses Programm archiviert nicht; Originalanhänge unverändert separat aufbewahren. Vor produktiver Weitergabe im eigenen Umfeld empfiehlt sich die kurze [Windows-Abnahme](../../docs/VIEWER-150-ABNAHME.md).

## Installieren

1. Windows mit **Outlook Classic** (x86 oder x64), .NET Framework 4.8 und Microsoft
   Edge WebView2 Runtime. Neues Outlook, Web, Mac und ARM64-Outlook werden nicht
   unterstützt. Es werden keine Microsoft-Komponenten ungefragt nachinstalliert.
2. Die einzelne Offline-Installationsdatei **`viewer-1.5.1-setup.exe`** und die zugehörige
   Prüfsumme **`viewer-1.5.1-setup.exe.sha256`** aus dem offiziellen
   [GitHub-Release](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.1)
   beziehen. Der Installer ist aktuell unsigniert; die Prüfsumme prüft die Dateiintegrität,
   ist aber kein Herausgebernachweis. Windows-/Office-Schutz nicht umgehen.
3. Outlook schließen, Setup doppelklicken und dem deutschen Assistenten folgen.
   Setup erkennt Outlook Classic automatisch, wählt die passende Bitness (x86/x64)
   und richtet die gebündelten Offline-Prüfwerkzeuge samt privater Java-21-Laufzeit
   (`jlink`, ohne Änderung an `JAVA_HOME`/`PATH`) lokal ein. Keine manuelle ZIP-Entpackung,
   kein Konto und kein Lizenzschlüssel. Eine alte italienische Vorschau bei Konflikt
   zuerst mit deren Original-Setup entfernen.
4. Outlook starten. In einer Rechnungs-Mail **Belegvisier → Rechnung anzeigen** (bis 1.5.0: Reiter **E-Rechnungen**)
   oder **Rechnung prüfen** öffnen.

## Benutzen

- **Anzeigen & Zweifenstervergleich:** XRechnung UBL/CII und ZUGFeRD-/Factur-X-PDFs lokal anzeigen und drucken.
  Bei hybriden Rechnungen **„Original-PDF gegenüberstellen“** wählen: Links steht
  das Original seitenweise als lokal gerastertes Bild (auch bei Scans ohne PDF-Text), rechts die
  strukturierten Rechnungsdaten. „Zurück“ und „Weiter“ wechseln die PDF-Seite,
  „Vorherige Rechnung“ und „Nächste Rechnung“ den Rechnungsanhang.
  Keine automatische Aussage zur inhaltlichen Übereinstimmung. Wenn die Bildvorschau nicht
  möglich ist, lässt sich das Original nach Bestätigung separat öffnen.
- **Original speichern:** Speichert unveränderte Bytes der ausgewählten Rechnung.
  Bestehende Zieldateien werden nicht still überschrieben; keine GoBD-Archivierung.
- **Rechnung prüfen (Offline-Validierung):** Führt auf ausdrücklichen Klick die lokale
  Regelprüfung mit KoSIT 1.6.3 (XRechnung `2026-08-31`), veraPDF 1.30.4 und allen fünf
  offiziellen FeRD-2.5.2-Profilen aus; siehe [Validierung](VALIDIERUNG-DE.md).
  Der Prüfbericht zeigt eine klare Prüfübersicht je Bereich (ohne falsches Grün),
  Basisinformationen inkl. **SHA-256** der Originaldatei sowie nach Schweregrad
  (*Alle*, *Fehler*, *Warnungen*, *Hinweise*) filterbare Detailbefunde.
- **Prüfbericht & gemeinsamer Export:**
  - **Als PDF speichern …** speichert den Bericht direkt als Standard-PDF (ehrlich ohne PDF/A-2b-Behauptung); zusätzlich stehen **Als PDF drucken …**, **CSV**, **TXT** und **Validator-XML speichern …** (unveränderte Rohberichte der eingesetzten Validatoren) zur Verfügung.
  - **Rechnung & Prüfbericht speichern …** legt das bytegetreue Rechnungsoriginal und den dazugehörigen PDF-Prüfbericht gemeinsam in einem gewählten lokalen Ordner ab, ohne bestehende Dateien still zu überschreiben.
  - Der Viewer sendet keine Datei. Vor manueller Weitergabe den Inhalt auf vertrauliche Rechnungsdaten prüfen.
- **Nach Updates suchen:** Ruft ausschließlich auf ausdrückliche Benutzeraktion öffentliche
  GitHub-Release-Metadaten ab. Es finden keine automatischen Hintergrundabfragen statt.
  Heruntergeladene Updates werden lokal per SHA-256 geprüft.

## Aktualisieren, zurückfallen, entfernen

- Outlook schließen, neue Setup-Datei ausführen (oder im Reiter **Belegvisier** (bis 1.5.0: **E-Rechnungen**) über **Nach Updates suchen** aktualisieren). Die bisherige Paketkopie bleibt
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
eine einzelne Offline-Setup-EXE samt gebündelter `jlink`-JRE 21, Offline-Validatoren und SHA-256.
Der Installerbau benutzt vorab das geprüfte Windows-ZIP und verifiziert die enthaltenen
PE-Architekturen. Releases werden ausschließlich bewusst vom Betreiber freigegeben;
die native CI startet Outlook Classic nicht.

## Prüfstatus und Prüfvermerk in Outlook

Im Hauptfenster von Outlook Classic und in geöffneten E-Mails gibt es den
eigenen Reiter **Belegvisier** (bis 1.5.0: **E-Rechnungen**) mit **Rechnung anzeigen**, **Rechnung prüfen**,
Prüfstatus, Vermerk, Nach Updates suchen, Kurzanleitung und Versionsinfo.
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

Die aktuelle Version verarbeitet keine Anhänge beim Maileingang,
beim Öffnen oder beim bloßen Auswählen einer E-Mail. Die Anzeige liest den
Anhang erst nach „Rechnung anzeigen“. Validierung läuft ausschließlich nach
„Rechnung prüfen“. Beim Wechsel der E-Mail zeigt das Menüband nur bereits
vorhandene Ergebnisse für dieselbe Mailversion und Anlage. Keine automatische
Änderung von E-Mails. Berichte werden lokal erstellt und nur auf ausdrückliche
Aktion exportiert. Auch eine erfolgreiche E-Rechnungsvalidierung ersetzt
keine Prüfung auf Schadsoftware (Virenscan). Automatische Eingangsprüfung
bleibt zurückgestellt (#38).
