# AGENTS.md – Verbindliche Arbeitsregeln (Outlook-Classic-Viewer)

## Einstieg für jeden Agenten
1. Lies vor jeder neuen Aufgabe `ROADMAP.md`, das zugewiesene GitHub-Issue, dessen Abhängigkeiten und relevante Freigabe-/Sicherheitsdokumentation. Prüfe aktuellen Branch, offene PRs und tatsächlichen Implementierungsstand. Issue-Nummern sind keine Bearbeitungsreihenfolge.
2. Arbeite an genau einem abgegrenzten Issue pro Arbeitsabschnitt; separater Branch vom aktuellen `main`, separater PR mit Tests, Nachweisen und offenen Blockern. Abhängige Arbeiten erst nach Review/Freigabe der Vorgänger. Keine automatischen Merges, Releases oder Deployments.
3. Bei Konflikten zwischen Roadmap, Issues und aktuellem Stand: transparent dokumentieren, keine Freigabe oder Architekturänderung erfinden. Bestehenden Code und getestete Open-Source-Komponenten bevorzugen. Keine unnötigen Frameworks, Dienste oder Features.

## Produktgrenzen & Abgrenzung zu Belegschmiede
- **Dieses Repository (`Bee-Schmiede-ORG/e-invoiceviewer`):** enthält ausschließlich den **BEE-SCHMIEDE E-Rechnung Viewer** für Outlook Classic (inkl. Upstream-Basis Thunderbird/Android).
  - Eigenständiges Add-in mit lokaler Anzeige, manueller Validierung und Export. Kein PostgreSQL- oder Archivzwang; keine Verarbeitung bei bloßem Maileingang/Öffnen/Auswählen.
  - Offene Viewer-Aufgaben (`#64`–`#67`, `#43`, `#9` Viewer-Anteil) werden hier geführt; `#38` bleibt zurückgestellt. Fehler, Sicherheit, Stabilität und praktische Ziel-PC-Abnahme (`v1.4.0`) priorisieren.
- **GoBD-Archiv (`Belegschmiede`):** wird als eigenständiges Produkt in einem eigenen Repository geführt (`Bee-Schmiede-ORG/belegschmiede`, ausgegliedert gemäß `#69`).
  - Archiv-Issues, Archiv-Roadmap und Archiv-Implementierung finden ausschließlich dort statt – **keine** Archiv-Implementierung in diesem Repository.
- **Minimaler lokaler Übergabevertrag:** Der Viewer speichert unveränderte Originaldateien in einen konfigurierbaren lokalen Eingangsordner; Belegschmiede importiert eigenständig. Keine direkte Outlook-Kopplung, keine gemeinsamen Datenbankzugriffe, getrennte Installer, Versionen (`viewer-v*` vs. `archiv-v*`) und Releases.

## Sicherheit und Abnahme
- Nur synthetische/fiktive Rechnungen, keine echten Kunden-/Produktionsdaten, Geheimnisse oder Zugangsdaten im Repository. Geeignete offizielle Testdaten selbst beschaffen (Quellen `#65`); Lizenz/Herkunft prüfen.
- Originale bytegleich erhalten, keine ungefragte Löschung/Überschreibung oder Zusammenführung. Rechnungsdaten nicht übertragen; externe Ressourcen zur Laufzeit vermeiden. Keine Windows-/Office-Sicherheitsfunktionen umgehen.
- Automatisierte Tests plus tatsächliche Windows-/Outlook-Abnahme entsprechend Issue. Fehlende Testumgebung oder Nachweise als offen kennzeichnen, keine fingierten Ergebnisse.
- Kleine, alltagstaugliche Lösung für einen Anwender priorisieren; Betreiber nur bei echten Blockern oder notwendigen Entscheidungen einbeziehen. Änderungen, Tests und Restrisiken im PR dokumentieren.
