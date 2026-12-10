# Freigabecheck: BEE-SCHMIEDE E-Rechnung 1.2.0

**Geprüfter Windows-Kandidat, noch nicht öffentlich veröffentlicht.**

- [Windows-CI](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48568658035)
  grün. Einzelsetup SHA-256 `b65511ccaf187833f9f508dc0f156ae0c48a56c423ac1e6157b8665274de47f9`.
  [Defender](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48571260412/job/149239601733) mit aktivem Echtzeitschutz: kein Fund am Setup, an
  entpackten Komponenten oder am nativen Paket. Der Installer ist nicht
  signiert; Windows kann deshalb vor dem unbekannten Herausgeber warnen.
- [WebView2-Audit](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48570992048/job/149238654733): die beanstandete Verbindung tritt bei leerer
  Ansicht ohne Verarbeitung einer Rechnung auf. Zweck ist der Microsoft-
  Edge-Konfigurationsdienst. Bei zwei synthetischen Rechnungsanzeigen gab
  es keinen entsprechenden Transfer oder einen Übertragungsnachweis des
  Markers. Einzelheiten und Grenzen im [Sicherheitsreview](../SECURITY-REVIEW.md).
- Outlook-Funktion und frühere Netzmessung wurden vom Betreiber positiv
  rückgemeldet. Das bleibt eine Betreiberangabe ohne aufgeschlüsselte
  Laufprotokolle des aktuellen Builds.

## Noch nicht belegte Freigabekriterien

- **W30/W41 (Ziel-Windows):** Für den aktuellen Gesamtstand fehlt der
  praktische Nachweis von Outlook einschließlich manueller Prüfung mit
  echtem lokalem Validator und der ausbleibenden Anhangsverarbeitung bei
  Eingang/Öffnen/Auswahl. Der WebView2-Befund selbst ist eingeordnet. Auf
  Windows nur synthetische Belege verwenden und Schutzfunktionen aktiviert
  lassen. Bereits ausgeführte Nachweise beilegen statt Tests zu wiederholen.
- **W23/W25/W31 (Ziel-Windows):** Installations-/Update-/Rückfallnachweis in
  echtem Outlook Classic sowie der dokumentierte Ziel-PC-Scan mit aktivem
  Defender sind vom erfolgreichen Windows-Runner-Test zu unterscheiden.
  Keine ausgeführten Einzeltests voraussetzen, die nicht belegt sind.

Das Setup installiert den Viewer, nicht Java oder Regelpakete. Anzeigen,
Drucken und Speichern kommen ohne diese aus. Die formale Prüfung setzt
die [lokale Prüfumgebung](../outlook/classic/VALIDIERUNG-DE.md) voraus.
Die erste Version verarbeitet Anhänge ausschließlich auf Anforderung.
#38 (automatische Eingangsprüfung), #43 (Lesebereich), #51 (gemeinsamer Export)
und Archivierung sind nicht Teil dieses Releases.

Tag `viewer-v1.2.0` und öffentlicher Download erst nach Abnahme. Danach
Download ohne Anmeldung, SHA-256 und Updateerkennung aus der älteren
Viewer-Version am öffentlichen Release prüfen.
