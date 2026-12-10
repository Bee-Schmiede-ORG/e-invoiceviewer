# Roadmap – BEE-SCHMIEDE E-Rechnung (Windows-Viewer und Archiv)

**Stand:** 10.12.2026  
**Aktuelles Release:** **[BEE-SCHMIEDE E-Rechnung 1.4.0 (`viewer-v1.4.0`)](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.4.0)** auf `main` gemergt und veröffentlicht (CI grün; **praktische Ziel-PC-Abnahme in echtem Outlook Classic noch offen**).

## Ziel und Grenzen

Ein Windows-PC, Microsoft Outlook Classic, ungefähr zehn Eingangsrechnungen monatlich. Zuerst ein deutscher Offline-Viewer (**Phase A – funktional umgesetzt & eingefroren, praktische Ziel-PC-Abnahme von v1.4.0 ausstehend**), anschließend ein unabhängiges lokales GoBD-Archiv (**Phase B – offen**). Keine eigene Buchhaltung, kein DATEV, kein Docker, kein Webdashboard, kein externer Server, kein Abo oder Lizenzserver, keine Telemetrie. Optionaler Internetzugriff ausschließlich für die manuelle Updateprüfung und den bewusst gewählten Download; Rechnungsanzeige, Validierung und Archivbetrieb funktionieren vollständig offline. Keine echten Rechnungen, personenbezogenen Daten oder Geheimnisse in GitHub.

---

## Phase A – Outlook-Classic-Viewer (technisch umgesetzt mit v1.4.0, Ziel-PC-Abnahme offen)

Alle Kern- und Komfortfunktionen der ersten Produktphase wurden umgesetzt, in `main` zusammengeführt ([PR #63](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/63) + Nachweis-Doku) und als **`viewer-v1.2.0`**, **`viewer-v1.3.0`** und **`viewer-v1.4.0`** veröffentlicht. Der Viewer ist jetzt funktional eingefroren; als letzter Schritt vor Phase B steht die protokollierte praktische Abnahme von `v1.4.0` auf einem echten Windows-PC mit Outlook Classic an (siehe [VIEWER-RELEASE-ABNAHME.md](docs/VIEWER-RELEASE-ABNAHME.md)).

| Issue | Status | Umgesetzter Stand in `main` (`v1.4.0`) |
|---|---|---|
| [#1](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/1) | Erledigt | Bestandsaufnahme, Outlook-Architektur, Lizenzinventar ([ISSUE-01-BESTANDSAUFNAHME.md](docs/ISSUE-01-BESTANDSAUFNAHME.md)) |
| [#2](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/2) | Erledigt | Stabile Outlook-Classic-Integration, eigener Menüband-Reiter **E-Rechnungen**, deutsche Oberfläche |
| [#3](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/3) | Erledigt | Lokale Offline-Visualisierung deutscher XRechnung (UBL und CII), Preisbasis, Steuerwährung, Druck |
| [#4](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/4) | Erledigt | ZUGFeRD / Factur-X: eingebettetes Rechnungs-XML aus PDF auslesen, Original unverändert erhalten |
| [#14](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/14) | Erledigt | Eigenständige Windows-Releases (`viewer-v1.2.0` bis `1.4.0`), SHA-256-verifiziertes 1-Klick-Selbstupdate und Rückfall |
| [#22](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/22) | Erledigt | Bytegetreues Speichern unveränderter Rechnungsoriginale ohne stilles Überschreiben |
| [#23](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/23) | Erledigt | ZUGFeRD-Zweifenstervergleich: seitenweise lokal gerastertes Original-PDF neben strukturierten XML-Daten |
| [#24](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/24) | Erledigt | Lokale Offline-Validierung mit gebündelter `jlink`-JRE 21, KoSIT 1.6.3, XRechnung `2026-08-31`, veraPDF 1.30.4 und allen 5 FeRD-2.5.2-Profilen |
| [#26](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/26) | Erledigt | Robuste Outlook-Classic-Erkennung (Registry/PE-Architektur), Build-/Startdiagnose, vollständige deutsche UI |
| [#27](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/27) | Erledigt | Einziger deutscher Offline-Windows-Installer (`viewer-1.4.0-setup.exe`) mit automatischer x86/x64-Auswahl, Upgrade, Rückfall & Deinstallation |
| [#34](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/34) | Erledigt | Abgesicherte Verarbeitung (Bounded PDF-/Java-Worker, Mustang deaktiviert, Defender-/WebView2-Nachweise in [SECURITY-REVIEW.md](SECURITY-REVIEW.md)) |
| [#44](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/44) | Erledigt | Offizieller Regelkatalog, Abdeckungsmatrix aller 5 FeRD-2.5.2-Profile ([RULE-INVENTORY.md](docs/validation/RULE-INVENTORY.md)) und Regel-Wartungsworkflow |
| [#51](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/51) | Erledigt | Originalrechnung und PDF-Prüfbericht gemeinsam lokal in einem Zielordner speichern (SHA-256-gebunden) |
| [#62](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/62) | Erledigt | Verständliche Prüfübersicht je Bereich, Schweregradfilter, SHA-256, direkter Standard-PDF-, CSV-, TXT- und Validator-XML-Export |

**Dokumentierte Nachweise & Abnahmeunterlagen:**  
[Windows-Anleitung](outlook/classic/WINDOWS-DE.md) · [Validierung](outlook/classic/VALIDIERUNG-DE.md) · [Outlook-Testcheckliste](docs/OUTLOOK-TESTCHECKLISTE.md) · [Release-Abnahme](docs/VIEWER-RELEASE-ABNAHME.md) · [Sicherheitsreview](SECURITY-REVIEW.md)

### Offene Folgeideen für den Viewer (optional, nach Bedarf)

| Issue | Priorität | Inhalt |
|---|---|---|
| [#43](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/43) | P2 | Outlook Classic: Prüfstatus am Lesebereich und sichere Vermerke für HTML-/RTF-Mails |
| [#38](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/38) | Zurückgestellt | Freiwillige lokale automatische Eingangsprüfung (weiterhin bewusst ausgeschlossen; erfordert separate Freigabe) |
| *(optional später)* | – | Echte veraPDF-geprüfte **PDF/A-2b**-Ausgabe für den PDF-Prüfbericht (aktuell ehrlicher Standard-PDF-Export) |

### Feste Sicherheits- und Funktionsgrenzen des Viewers
- **Nur manuelle Verarbeitung:** Weder Maileingang noch Öffnen oder Auswahl einer E-Mail lösen das Einlesen oder Prüfen eines Anhangs aus. **„Rechnung anzeigen“** öffnet die Ansicht; **„Rechnung prüfen“** löst die formale Prüfung nach ausdrücklichem Klick aus.
- Das Outlook-Menüband zeigt nur bereits ermittelte Ergebnisse für dieselbe Mailversion und Anlage (flüchtig im Arbeitsspeicher). Kein stiller Neucheck und keine automatische Änderung von E-Mails.
- Prüfbericht, PDF-, TXT-, CSV- und XML-Export weisen klar darauf hin: Eine formale E-Rechnungsvalidierung ersetzt weder eine Schadsoftwareprüfung (Virenscan) noch eine fachliche/steuerliche Prüfung und stellt kein GoBD-Archiv dar.

---

## Phase B – Eigenständiges lokales GoBD-Archiv (offen)

Der Viewer bleibt vollständig unabhängig vom Archiv. Phase B startet erst nach bewusster Entscheidung des Betreibers.

| Reihenfolge | Issue | Ergebnis |
|---|---|---|
| B1 | [#5](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/5), [#11](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/11) | GoBD-Abnahmematrix und Speicherstadt-Bausteine/Lizenzentscheidung; parallel möglich, Ergebnisse abgleichen |
| B2 | [#6](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/6) | Nativer PostgreSQL-Dienst auf Windows; automatischer Ordnerimport, `bytea`, Original/Index/Journal atomar |
| B3 | [#7](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/7) | DB-Rollen, Aufbewahrungssperren, Integritätskontrollen, Journal |
| B4 | [#8](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/8) | Versionierte Sicherung, USB-Schutzkopie und getesteter Restore |
| B5 | [#12](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/12) | Betriebsprüfung: Z1/Z2-Lesezugriff und softwareunabhängiger Z3-Prüfungsexport |
| B6 | [#13](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/13) | PC-Wechsel, vollständiges Restore-Paket und offener Gesamtexport, Software-Ausstieg |
| B7 | [#15](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/15) | Altbestandsimport 2025/2026 und weitere Jahre (technisch nach #6/#7 möglich) |
| B8 | [#9](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/9) | Unabhängige Gesamtsicherheitsprüfung der Outlook- und Archivkomponenten |
| B9 | [#10](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/10) | Separater Archiv-Installer, sichere Updates und End-to-End-Abnahme |

**Meilenstein B:** Nachgewiesene Erfüllung der einschlägigen Anforderungen im vorgesehenen dokumentierten Betrieb anhand [#5](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/5); keine gesetzlich nicht erforderliche Zertifizierung verlangen. Keine Freigabe mit offenen Pflichtanforderungen, ungetestetem Restore oder kritischen/hohen Sicherheitsbefunden. Keine vollständige Portierung von fremdem Code ohne vorherige AGPL-/ISC-Lizenzentscheidung.

**Altbestand:** Vorhandene XML-, Hybrid-PDF- und gewöhnliche PDF-Rechnungen sowie relevante Begleitunterlagen unverändert übernehmen; Quelldateien/Mails nicht löschen. Historischen Eingang und tatsächlichen Importzeitpunkt getrennt dokumentieren, keine Rückdatierung. Abgleich gegen Buchführung und Importbericht je Jahr; fehlende Originale/Fehler sichtbar machen.

---

## Installation, Update- und Release-Modell

- **Zwei eigenständige Produkte, ein Repository:** Getrennte Produktidentitäten und Versionsreihen – Viewer (`viewer-vX.Y.Z`) läuft ohne Archiv/DB, Archiv (`archiv-vX.Y.Z`) läuft später ohne Outlook/Viewer.
- **Viewer-Installer:** Einziger deutscher Offline-Installer (`viewer-X.Y.Z-setup.exe` + `.sha256`) mit gebündelter privater `jlink`-JRE 21 und Offline-Validatoren; ZIP nur für Entwicklung/Notfälle.
- **Freigabeprinzip:** PR/CI baut und testet, veröffentlicht aber niemals automatisch. Der Betreiber gibt jedes Release explizit frei. Fehlende Authenticode-Signatur wird offen ausgewiesen; der SHA-256-Hash dient der Integritätsprüfung, ersetzt aber keinen unabhängigen Herausgebernachweis.
- **Updatepfad (umgesetzt im Viewer, später für #10 wiederverwenden):**
  - Ausschließlich manuelle Abfrage über **„Nach Updates suchen“** im Outlook-Menüband – **keine automatischen HTTP-Hintergrundabfragen** beim Start.
  - Abruf öffentlicher GitHub-Release-Metadaten ohne Anmeldung/Token und ohne Belegdaten; strikte Filterung auf den eigenen Produktpräfix (`viewer-v*`), keine Drafts/Prereleases, keine Fremd-URLs.
  - Bewusster 1-Klick-Updatepfad mit lokaler SHA-256-Verifikation des geladenen Installers; die bisherige Version bleibt lokal als Rückfall erhalten.
- **Archiv-Upgrade (Phase B):** Natives PostgreSQL nur lokal mit getrennten Rollen, kein ungefragtes Verändern fremder Instanzen. Vor Schemaänderungen Import pausieren, verifiziertes Backup erstellen, versionsgeführt migrieren; keine Löschung des Archivs bei Deinstallation.

## Sicherung, Prüfung, Ausstieg (Phase B)

Monatliche verschlüsselte USB-Kopie (rotierende getrennte Medien empfohlen), unabhängig vom alten Rechner wiederherstellbar, plus zeitnahe versionierte Sicherung gemäß [#5](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/5)/[#8](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/8). Technisches Restore-Paket und offener Gesamtexport desselben Archivstands, Schlüssel getrennt aufbewahren. Originale, Journal, Index, Konfiguration, Versions-/Installationsinformationen und Integritätsnachweis enthalten. Das Finanzamt erhält einen separaten zweckgebundenen Prüfexport, keine privaten Backups. Z1/Z2/Z3, Systemwechsel, Fristen und Fortbestand der Auswertbarkeit nach [#5](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/5)/[#12](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/12)/[#13](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/13) sicherstellen. Keine automatische Löschung.

## Arbeitsregeln

Ein Issue pro Arbeitsabschnitt, eigener Branch und sauberer PR gegen `main`. Keine automatischen Releases ohne Betreiberfreigabe. Bestehende Komponenten wiederverwenden, klein und pragmatisch bleiben. Tests, Blocker und Abweichungen transparent dokumentieren. Keine echten Rechnungen, Produktionsdaten oder Geheimnisse im Repository.
