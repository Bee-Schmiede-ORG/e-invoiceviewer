# Regelwerksstände pflegen

Das Regal für belegte Versionen ist [validation-versions.json](../outlook/classic/validation-versions.json).
Es unterscheidet den **tatsächlich freigegebenen Laufzeitstand** von dem zuletzt **beobachteten Upstream-Stand**.
KoSIT 1.6.3, XRechnung 3.0.2 (Regelpaket 2026-08-31) und dessen CEN 1.3.16 laufen zusammen.
Die separat publizierten CEN-Pakete 1.3.17 sind Referenzen, kein Ersatz für die in KoSIT gebündelten Dateien.
FeRD 2.6 ist eine beobachtete Veröffentlichung, keine aktive Validierung. Mustang 2.26.0 bleibt gesperrt.

## Wöchentliche Prüfung

Nach Aufnahme in den Standardbranch prüft [der Workflow](../.github/workflows/validation-rule-monitor.yml)
montags um **06:22 UTC** die offiziellen Releases auf GitHub und die offiziellen FeRD-Publikationen.
Neue Versionen oberhalb des beobachteten Stands erzeugen ein Review-Issue; der gleiche Quellen-/Versionsmarker
wird auch in geschlossenen Issues gesucht. Pull Requests führen ausschließlich Offline-Tests ohne Schreibrechte aus.
Ohne sicher erkannte Quelle schlägt der Check fehl, statt Versionen zu raten. Kein Workflow installiert oder
ersetzt Regeln, erzeugt ein Release oder aktiviert die Eingangsprüfung.

Nur Metadaten ohne Schreibzugriff abfragen:

```text
python3 tools/validation_maintenance.py check
```

## Aktualisierung und Rückfall

1. Neue Pakete nur aus einem Upstream im Manifest beziehen. Herkunft, SHA-256, Lizenz/Notices,
   Sicherheitslage, Validator-Kompatibilität und erwartete Regel-IDs prüfen. Der App-Check nutzt
   die unveränderten Versionspins; Manifest und Laufzeitpins im selben PR aktualisieren und reproduzierbar prüfen.
   Ein Wechsel von CEN ist kein Austausch einzelner Dateien im KoSIT-Regelpaket.
2. Die bestehende Freigabe und den aktuellen Stand **vor** einer Änderung getrennt aufbewahren. Für den älteren
   Teststand 1.1.1 enthält das Manifest Commit, CI-Artefakt und den SHA-256-Wert der EXE. GitHub-Artefakte können
   ablaufen; die EXE mit exakter Prüfsumme aufbewahren. Der Hash ersetzt keine Signatur oder Freigabe;
   nicht auf ein dauerhaft verfügbares CI-Artefakt vertrauen. Archivierte EXE nicht ungeprüft ausführen.
3. Eigene Werkzeuge nur zur Vorbereitung verwenden. Der Staging-Ordner darf noch nicht existieren;
   es wird kein Validator gestartet und keine installierte Datei überschrieben:

```powershell
py -3 tools/validation_maintenance.py verify-viewer C:\Testpakete\viewer-1.1.1-setup.exe
py -3 tools/validation_maintenance.py stage --rules C:\Testpakete\xrechnung-3.0.2-validator-configuration-2026-08-31.zip --jar C:\Testpakete\validator-1.6.3-standalone.jar --output C:\Testpakete\Validation-1.1.1
```

4. **Nur im isolierten Windows-Testprofil:** Outlook und den separaten Viewer schließen. Bei einem Rückfall
   vorhandenen Ordner `%LOCALAPPDATA%\BeeSchmiede\EInvoiceViewer\Validation` separat sichern; den geprüften,
   vorbereiteten Ordner als `Validation` einsetzen. Wenn sich die App-Pins geändert haben, den passenden,
   verifizierten Teststand daneben wiederherstellen (vorhandenen Setup-Rückfall benutzen).
   Outlook erst danach öffnen. Synthetische gültige und ungültige XRechnung erneut prüfen; Version, Meldungen,
   Offline-Verhalten und Rückfall protokollieren. Kein produktives Profil und keine echten Rechnungen.
5. Die Offline-Tests üben das bitgetreue Neustaging eines vorigen Pakets aus,
   lehnen vertauschte Prüfsummen ab und schützen bereits existierende Ausgaben vor Überschreiben.
   Das ist kein durchgeführter Setup-/Outlook-Rückfalltest; der steht auf echtem Windows noch aus.

Die Validierung lädt keine Dateien herunter. Der optionale fachliche Regelstand und das App-Setup werden
nach den bestehenden Freigabeschritten bereitgestellt, nicht durch den Monitor ersetzt.
