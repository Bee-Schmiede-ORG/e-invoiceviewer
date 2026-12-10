# AGENTS.md – Verbindliche Arbeitsregeln

## Einstieg für jeden Agenten
1. Lies vor jeder neuen Aufgabe `ROADMAP.md`, das zugewiesene GitHub-Issue, dessen Abhängigkeiten und relevante Freigabe-/Sicherheitsdokumentation. Prüfe aktuellen Branch, offene PRs und tatsächlichen Implementierungsstand. Issue-Nummern sind keine Bearbeitungsreihenfolge.
2. Arbeite an genau einem abgegrenzten Issue pro Arbeitsabschnitt; separater Branch vom aktuellen `main`, separater PR mit Tests, Nachweisen und offenen Blockern. Abhängige Arbeiten erst nach Review/Freigabe der Vorgänger. Keine automatischen Merges, Releases oder Deployments.
3. Bei Konflikten zwischen Roadmap, Issues und aktuellem Stand: transparent dokumentieren, keine Freigabe oder Architekturänderung erfinden. Bestehenden Code und getestete Open-Source-Komponenten bevorzugen. Keine unnötigen Frameworks, Dienste oder Features.

## Zwei unabhängige Produkte in einem Repository
- **Outlook-Classic-Viewer:** eigenständiges Add-in mit lokaler Anzeige, manueller Validierung und Export. Kein PostgreSQL- oder Archivzwang; keine Verarbeitung bei bloßem Maileingang/Öffnen/Auswählen. Komfort- und UI-Arbeiten #64–#67 sowie #43 abstimmen, danach Feature-Freeze; Fehler, Sicherheit, Stabilität und praktische Ziel-PC-Abnahme priorisieren. #38 bleibt zurückgestellt.
- **GoBD-Archiv:** eigenständige lokale Windows-Anwendung mit nativem PostgreSQL (Loopback, getrennte Rollen), automatischem Ordnerimport, geschützten Originalen und Prüfexport. Muss ohne Outlook und Viewer funktionieren. Keine Cloud, Docker, externe Server, Telemetrie, Buchhaltung oder Lizenzserver.
- Gemeinsame Parser, Datenmodelle oder Hilfsbibliotheken nur wiederverwenden, wenn sinnvoll und ohne unnötige Kopplung. Schnittstelle zunächst unveränderte Dateien im Eingangsordner; optionale direkte Komfortintegration später nur nach Freigabe. Getrennte Installer, Produktidentitäten, Versionen (`viewer-v*`, `archiv-v*`), Updates und Abnahmen; keine gegenseitigen Installationspflichten.

## Verbindliche Reihenfolge Archivphase
Archivphase erst nach ausdrücklicher Betreiberfreigabe gemäß Roadmap starten. Keine Architekturimplementierung vor den Entscheidungen aus #5 und #11.

1. **B1: #11 (Speicherstadt/Belegt, `gobd-kern`) und #5 (GoBD-Abnahmematrix)** zuerst, parallel möglich. Upstream-Komponenten, native PostgreSQL-Kompatibilität, Rollen, SQL-Sperren, Journale, Export, Tests und Lizenzpflichten prüfen. Möglichst vorhandene geeignete Module nutzen. Keine AGPL-Codeübernahme vor dokumentierter Lizenzentscheidung und Betreiberfreigabe. Ergebnisse beider Issues abgleichen.
2. **B2: #6** Datenbasis und automatischer Ordnerimport.
3. **B3: #7** Rechte, Aufbewahrungssperren, Journal und Integritätskontrollen.
4. **B4: #8** Backups und nachgewiesene Wiederherstellung.
5. **B5: #12** Z1/Z2/Z3-Prüfzugriff und unabhängiger Export.
6. **B6: #13** PC-Wechsel, Wiederherstellung und Software-Ausstieg.
7. **B7: #15** Altbestand (nach #6/#7 vorziehbar, Abhängigkeiten beachten).
8. **B8: #9** unabhängiges Sicherheits- und Gesamt-Review; Freigabeblocker beheben.
9. **B9: #10** separater Archiv-Installer, Updates und End-to-End-Abnahme.

Die Roadmap und konkreten Issue-Abhängigkeiten bleiben maßgeblich für Detailentscheidungen. Keine Umgehung von Reviews oder Freigabegates.

## Sicherheit und Abnahme
- Nur synthetische/fiktive Rechnungen, keine echten Kunden-/Produktionsdaten, Geheimnisse oder Zugangsdaten im Repository. Geeignete offizielle Testdaten selbst beschaffen (Quellen #65); Lizenz/Herkunft prüfen.
- Originale bytegleich erhalten, keine ungefragte Löschung/Überschreibung oder Zusammenführung. Rechnungsdaten nicht übertragen; externe Ressourcen zur Laufzeit vermeiden. Keine Windows-/Office-Sicherheitsfunktionen umgehen.
- Automatisierte Tests plus tatsächliche Windows-/Outlook- bzw. PostgreSQL-Abnahme entsprechend Issue. Fehlende Testumgebung oder Nachweise als offen kennzeichnen, keine fingierten Ergebnisse. GoBD-Eignung anhand #5 und dokumentiertem tatsächlichem Betrieb belegen; keine pauschale Zertifizierung oder absolute Manipulationssicherheit behaupten.
- Kleine, alltagstaugliche Lösung für einen Anwender priorisieren; Betreiber nur bei echten Blockern oder notwendigen Entscheidungen einbeziehen. Änderungen, Tests und Restrisiken im PR dokumentieren.
