# AGENTS.md – Verbindliche Arbeitsregeln (Belegvisier)

## Einstieg für jeden Agenten
1. Lies vor jeder neuen Aufgabe `ROADMAP.md`, das zugewiesene GitHub-Issue, dessen Abhängigkeiten und relevante Freigabe-/Sicherheitsdokumentation. Prüfe aktuellen Branch, offene PRs und tatsächlichen Implementierungsstand. Issue-Nummern sind keine Bearbeitungsreihenfolge.
2. Arbeite pro Abschnitt an einem abgegrenzten Issue. Zusammengehörige Kandidatenänderungen auf einem gemeinsamen Arbeitsbranch ab `main` konsolidieren; keine PRs oder Worktrees ohne Prüfnutzen. Keine automatische Integration, Veröffentlichung oder Bereitstellung. `#65`: PoC abgeschlossen; bestehender sicherer Renderer bleibt. Vor einer genehmigten Integration gelten die Nachweise unter „Lokale Entwicklung und Abnahme“.
3. Bei Konflikten zwischen Roadmap, Issues und aktuellem Stand: transparent dokumentieren, keine Freigabe oder Architekturänderung erfinden. Bestehenden Code und getestete Open-Source-Komponenten bevorzugen. Keine unnötigen Frameworks, Dienste oder Features.

## Produktgrenzen & Abgrenzung zu Belegschmiede
- **Dieses Repository (`Bee-Schmiede-ORG/e-invoiceviewer`):** enthält ausschließlich den **Belegvisier** für Outlook Classic (inkl. Upstream-Basis Thunderbird/Android).
  - Eigenständiges Add-in mit lokaler Anzeige, manueller Validierung und Export. Kein PostgreSQL- oder Archivzwang; keine Verarbeitung bei bloßem Maileingang/Öffnen/Auswählen.
  - Offene Viewer-Aufgaben (`#64`, `#66`, `#67`, `#43`, `#9` Viewer-Anteil) werden hier geführt; `#38` bleibt zurückgestellt. Fehler, Sicherheit, Stabilität und praktische Ziel-PC-Abnahme ([`v1.5.0`](docs/VIEWER-150-ABNAHME.md)) priorisieren.
- **GoBD-Archiv (`Belegschmiede`):** wird als eigenständiges Produkt in einem eigenen Repository geführt (`Bee-Schmiede-ORG/belegschmiede`, ausgegliedert gemäß `#69`).
  - Archiv-Issues, Archiv-Roadmap und Archiv-Implementierung finden ausschließlich dort statt – **keine** Archiv-Implementierung in diesem Repository.
- **Minimaler lokaler Übergabevertrag:** Der Viewer speichert unveränderte Originaldateien in einen konfigurierbaren lokalen Eingangsordner; Belegschmiede importiert eigenständig. Keine direkte Outlook-Kopplung, keine gemeinsamen Datenbankzugriffe, getrennte Installer, Versionen (`viewer-v*` vs. `archiv-v*`) und Releases.

## Namenswechsel und Wartung
- Belegvisier ist der sichtbare Produktname ab 1.5.1; BEE-SCHMIEDE bleibt der Herausgeber. Historische Releases bleiben unter ihrer damaligen Bezeichnung. Repository, Update-Tag und Asset-Namen, ProgID/CLSID, Windows-Deinstallationsschlüssel, Registry- und Speicherpfade bleiben stabil.
- Produktbranding gilt nicht für Originalrechnungen, neutrale Exporte oder Drittanbieter-Hinweise. Marken-/Namensprüfung und Weitergaberechte (#71) vor Freigabe klären.

## Lokale Entwicklung und Abnahme
- Windows-Agent für Builds und native Tests nutzen. Im Verlauf nur betroffene Unit-, Integrations- und UI-Szenarien prüfen. Gültige Nachweise nur bei gleichem Code, maßgeblichen Abhängigkeiten und relevanter Umgebung übernehmen.
- Vor Integration unabhängiges risikobasiertes Review; kritische Befunde beheben und gezielt nachtesten. Danach genau ein gebündelter lokaler Abschlusslauf mit x86-/x64-Artefakt, Offline-Installer, Defender für Installer und entpackte Inhalte, SHA-256 und synthetischen Testrechnungen.
- Keine GitHub Actions während der Entwicklung absichtlich oder über Push/PR-Ereignisse auslösen. Vor jedem Push tatsächliche Trigger prüfen; keinen Branchschutz ändern, keine verpflichtenden Freigabegates umgehen. Falls sich ein Lauf nicht sicher ausschließen lässt, lokal bleiben und begründen.
- In der Dokumentation lokale Ergebnisse, frühere GitHub-CI und offene echte Outlook-Abnahmen getrennt ausweisen. Ein unveröffentlichter Draft ist keine Freigabe und kein öffentliches Update.

## Sicherheit und Abnahme
- Nur synthetische/fiktive Rechnungen, keine echten Kunden-/Produktionsdaten, Geheimnisse oder Zugangsdaten im Repository. Geeignete offizielle Testdaten selbst beschaffen (Quellen `#65`); Lizenz/Herkunft prüfen.
- Originale bytegleich erhalten, keine ungefragte Löschung/Überschreibung oder Zusammenführung. Rechnungsdaten nicht übertragen; externe Ressourcen zur Laufzeit vermeiden. Keine Windows-/Office-Sicherheitsfunktionen umgehen.
- Automatisierte Tests plus tatsächliche Windows-/Outlook-Abnahme entsprechend Issue. Fehlende Testumgebung oder Nachweise als offen kennzeichnen, keine fingierten Ergebnisse.
- Kleine, alltagstaugliche Lösung für einen Anwender priorisieren; Betreiber nur bei echten Blockern oder notwendigen Entscheidungen einbeziehen. Änderungen, Tests und Restrisiken im PR dokumentieren.
