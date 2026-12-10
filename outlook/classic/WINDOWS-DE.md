# E-Rechnungsviewer für Outlook Classic unter Windows

**Nicht freigegeben.** Vor Weitergabe [Windows-Abnahme](../../docs/OUTLOOK-TESTCHECKLISTE.md)
durchführen. Dieses Programm archiviert nicht; Originalanhänge unverändert
separat aufbewahren. Keine fachliche oder normative Validierung.

## Installation und Rückfall

1. Windows mit Outlook Classic x86 oder x64, .NET Framework 4.8 und Microsoft
   Edge WebView2 Runtime. Bitness in Outlook unter Datei → Office-Konto →
   Info zu Outlook nachsehen. Neues Outlook, Web und ARM64-Outlook sind nicht
   abgedeckt.
2. ZIP vollständig entpacken und Prüfsumme über einen vertrauenswürdigen Bezug
   vergleichen, z. B. `Get-FileHash .\viewer-1.0.0-windows.zip -Algorithm SHA256`.
   Dieses Paket ist ohne nachgewiesene Signatur. Prüfsumme ist kein
   Herausgebernachweis; Windows-/Office-Schutz nicht umgehen.
3. Outlook schließen, zur passenden x86/x64-Untermappe gehen und
   `OutlookSetup.exe` ausführen. „Installieren / aktualisieren“ kopiert das
   Paket in eine Benutzerablage und registriert das Fork-Add-in. Eine separat
   installierte italienische Vorschau zuerst mit deren Original-Setup entfernen.
4. Zum Aktualisieren das neuere Paket nach bewusster Auswahl herunterladen und
   sein Setup bei geschlossenem Outlook ausführen. „Vorherige Version
   wiederherstellen“ registriert die letzte vorhandene installierte Kopie.
   „Integration entfernen“ entfernt nur die Registrierung; weder Mails noch
   Paketkopien oder Einstellungen werden gelöscht. Keine Elevation.
5. Zur Fehlersuche Diagnose im Setup öffnen, keine Rechnungen oder private
   Pfade in Tickets posten. Beim Startabsturz entfernen statt
   „immer aktivieren“ zu erzwingen.

## Anzeige / Dateien

„E-Rechnungen → Rechnung anzeigen“ arbeitet lokal auf der ausgewählten Mail.
Unterstützte Anzeige: UBL Invoice/CreditNote 2.x und UN/CEFACT CII (Namespace
100), plus vorhandener italienischer Viewerpfad. Anzeige gemeinsamer
XRechnung-Felder, keine Prüfung einer bestimmten CIUS-/Releaseversion.
ZUGFeRD 2.x/Factur-X: CII in üblichen eingebetteten Dateien
`factur-x.xml`, `zugferd-invoice.xml`, `zugferd.xml` oder
`xrechnung.xml`. Kein Profilzertifikat; unbekannte Container und
nicht strukturierte PDFs werden nicht als E-Rechnung angezeigt. PDF auch
bei Abweichungen nicht als Ersatz für die strukturierten Daten verwenden.
Original-PDF ist nach expliziter Aktion im externen PDF-Programm zugänglich.

## Updates

„Nach Updates suchen“ ruft öffentliche GitHub-Release-Metadaten ab; kein
Konto, Token, Updater-Dienst oder automatischer Download. Lokale Ansicht und
Druck funktionieren ohne Netz. Optional bei geöffnetem Viewer höchstens
einmal täglich prüfen, standardmäßig aus. Prozesscache fünf Minuten, letzter
automatischer Abruf lokal gespeichert. Die Suche prüft höchstens drei
Seiten mit je 30 Veröffentlichungen; berücksichtigt nur veröffentlichte
stabile Tags `viewer-vX.Y.Z`. Link öffnet erst nach Auswahl die offizielle
Release-Seite, nicht den Installer. GitHub sieht technisch übliche
Verbindungsdaten, keine Rechnungsdaten. Release-Texte werden als Text gezeigt.

## Bau und Veröffentlichung

Windows, Python 3, .NET 8 SDK und .NET-Framework-Compiler:
`python outlook/classic/scripts/build.py`. NuGet SDK/PdfPig festgeschrieben.
Das ZIP und seine Prüfsumme landen in `dist/`. Der separate Windows-Workflow
erzeugt nur ein überprüfbares CI-Artefakt, nie ein GitHub Release. Erst nach
Betreiberfreigabe ein versionsidentisches Tag und Release-Asset anlegen.
Ältere gebaute Pakete für den Rückfall erhalten. Falls künftig Authenticode
eingesetzt wird, Signatur/Herausgeber vor Auslieferung verifizieren.
