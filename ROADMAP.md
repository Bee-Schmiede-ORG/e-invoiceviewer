# Roadmap – Belegvisier für Outlook Classic

**Stand:** 26.12.2026
**Aktuelles veröffentlichtes Release:** [Belegvisier 1.7.0](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.7.0) (veröffentlicht am 26.12.2026 nach Betreiberfreigabe; Rückfallstände: [Belegvisier 1.6.0](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.6.0) und [Belegvisier 1.5.1](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.1)). Die praktische Outlook-Abnahme bleibt offen.
- **Umgesetzter Umfang (1.7.0, Issues `#74`–`#79`):** `#74` Signaturbilder-/Anhangsfilter (`PR_ATTACHMENT_HIDDEN`, `PR_ATTACH_CONTENT_ID`) & bevorzugte Rechnungsauswahl; `#75` 3-Gruppen-Outlook-Menüband mit 4 Split-Buttons, `beeStatusMenu`, abhängigkeitsfreien BEE-SCHMIEDE-Vektor-Icons (`RibbonIcons.cs`) und DispIds `119`–`122`; `#76` optionale Ausgangsprüfung via `ApplicationEvents_11.ItemSend` (Standard `OutgoingCheckMode = 0` / Aus) samt 3-Button-Warndialog und Compose-Ribbon; `#77` vereinheitlichter 3-Tab-Viewer (`Rechnung`, `PDF-Vergleich`, `Prüfbericht & Befunde` inkl. Inline-Bericht), Live-Lesebereichsstatus und Erststart-Willkommensbanner; `#78` **`PDFsharp 6.2.4` (MIT)** – bewusst auf `6.2.x` gepinnt (nicht `6.5+`/AGPL) – für bytegleiche Mail-PDF-Anhangseinbettung (`/EmbeddedFiles`) und echte `veraPDF`-geprüfte PDF/A-2b-Prüfberichte; `#79` lokale synthetische Beispiel-Testmails nur per `Save()` (niemals `Send()`).
- **Lokale Release-Nachweise (1.7.0):** `tools/test_validation_maintenance.py` (7/7), `PortableTests.csproj`, `build.py` (x86/x64, `0 Warnungen, 0 Fehler`, `InvoiceEngineTests` 20/20 inkl. `.NET 4.8` PDFsharp, 6× Produktmetadaten `Belegvisier / BEE-SCHMIEDE / 1.7.0.0`), `test_handoff.py` (14/14), `test_hybrid_xml_sidecar.py` (12/12, 30 Laufzeitregeln bytegleich), `test_preview.py` (x64/x86), **`veraPDF 1.30.4` PDF/A-2b** (`isCompliant="true"`, `144/144` Regeln, `2090/2090` Checks), NSIS-3.13-Offline-Installer (`viewer-1.7.0-setup.exe`, `67.018.728` Bytes, SHA-256 `722332f124211bc23bf984474af5e13bd4c07b57f2fe36bc35cd93fef1cdf869`), Windows-Paket (`viewer-1.7.0-windows.zip`, `77.831.890` Bytes, SHA-256 `cf7268f84aaa1b736a29da053347affd725ac96b5854a463b5948e2b5a066104`) und Microsoft Defender (`1.1.26110.10` / Signaturen `1.467.178.0`, Installer, `373` entpackte Dateien / `126.783.998` Bytes und natives Paket ohne Befund). Details: [Abnahme 1.5.0 / 1.7.0](docs/VIEWER-150-ABNAHME.md#belegvisier-170-veröffentlichtes-release).
- **Weiterhin offen:** Praktische Outlook-Classic-Abnahme [W1–W7](docs/VIEWER-150-ABNAHME.md) inkl. der neuen 1.7.0-Funktionen (Ribbon/Icons, Live-Lesebereich, Beispiel-Testmails, `ItemSend`/Compose, Inline-Prüfbericht), Authenticode-Signatur, vollständiger DPMA-/EUIPO-Markenabgleich sowie ZUGFeRD 2.6 (ab 04.01.2027, getrennte Wartungsentscheidung nach manuellem FeRD-Download).

**Vorheriges Release:** [Belegvisier 1.6.0](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.6.0) (veröffentlicht am 22.12.2026 nach Betreiberfreigabe; Rückfallstand: [Belegvisier 1.5.1](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.1)).
- **Umgesetzter Umfang (1.6.0):** Vollständige Open-Source-Workflow-/UI-Parität (EN-16931-Anzeige, offizielle deutsche Codelisten, 178 Regelerklärungen, ZUGFeRD-1.0-Diagnose, WebView2-HTML→PDF-/Bündel-Export, Settings Hub, 5-Schritt-Einrichtungsassistent, 29 gehärtete Platzhalter/Unterordner, 500-Einträge-Protokoll, synthetische Beispielrechnungen, passives natives COM-`_FormRegionStartup`-Lesebereichsband, 3-Wege-Mailaktionen, manuelle Stapelverarbeitung sowie opt-in `InboxWatcher`). Unveränderte Leitplanken: `AutomaticMonitoring = false` als Standard, strikte Trennung vom GoBD-Archiv **Belegschmiede** (`Bee-Schmiede-ORG/belegschmiede`), keine kommerziellen Bibliotheken und keine Telemetrie.
- **Lokale Release-Nachweise (1.6.0):** `PortableTests.csproj` (`.NET 8.0.428` + `PdfPig`), `build.py` (x86/x64, `0 Warnungen, 0 Fehler`, 19/19 native Tests, 6× Produktmetadaten `1.6.0.0`), `test_handoff.py` (14/14), `test_hybrid_xml_sidecar.py` (12/12), NSIS-3.13-Offline-Installer (`viewer-1.6.0-setup.exe`, SHA-256 `773e2af3721028cf6be066d7490c26faa75ed7f3737280c843a5143ccd031425`) und Microsoft Defender (Installer, 342 entpackte Dateien, natives Paket ohne Befund).
- **Weiterhin offen:** Praktische Outlook-Classic-Abnahme [W1–W7](docs/VIEWER-150-ABNAHME.md) inkl. neuer Lesebereichsleiste/Assistent/Settings-Hub/Stapelverarbeitung, Authenticode-Signatur, vollständiger DPMA-/EUIPO-Markenabgleich sowie ZUGFeRD 2.6 (ab 04.01.2027, getrennte Wartungsentscheidung nach manuellem FeRD-Download).

**Historischer Draft-Kandidat:** `Belegvisier 1.5.2` (`viewer-v1.5.2`, Draft – keine Freigabe und kein öffentliches Update). Lokale Nachweise, unabhängiges Review und Defender-Scan stehen unverändert in [Abnahme 1.5.0 / 1.5.2](docs/VIEWER-150-ABNAHME.md#belegvisier-152-unveröffentlichter-draft-kandidat) und [SECURITY-REVIEW.md](SECURITY-REVIEW.md). ZUGFeRD 2.6 (ab 04.01.2027) bleibt eine getrennte Wartungsentscheidung nach manuellem FeRD-Download.

## Abschlussstand und Wartung

Belegvisier 1.5.1 ersetzt den E-Rechnungsviewer als aktuelle veröffentlichte Version. Repository, Updatekanal und Installationsidentität bleiben bestehen. Im Wartungsmodus (Stand 1.5.1/1.5.2): nur bestätigte Fehler, Sicherheitsprobleme, notwendige Aktualisierungen oder beauftragte Erweiterungen (wie die oben dokumentierte Betreiberentscheidung für den `1.6.0`-Kandidaten). Die noch offene Outlook-Praxis und der nicht vollständige Registerabgleich sind vom Betreiber als Restrisiken akzeptiert.

Der unveränderte veröffentlichte Offline-Installer (1.5.1) hat lokale Nachweise. [W1–W7](docs/VIEWER-150-ABNAHME.md) bleiben praktische Pflichtprüfungen. Signatur und Outlook-Netzwerkspur sind nicht ersetzt.

Gemeinsamer Stand für [#64](../../issues/64), [#66](../../issues/66), [#67](../../issues/67) und [#9](../../issues/9). [#65](../../issues/65) ist als Entscheidung abgeschlossen: KoSIT-PoC ausgewertet, kein Rendererwechsel. Für [#43](../../issues/43) behält `1.5.1`/`1.5.2` den Menüband-Weg; auf dem unveröffentlichten `1.6.0`-Kandidatenbranch ist zusätzlich eine passive `_FormRegionStartup`-Lesebereichsleiste umgesetzt (Praxisabnahme offen). Für [#38](../../issues/38) gilt auf `1.5.1`/`1.5.2` weiterhin zurückgestellt; der optionale `InboxWatcher` auf `1.6.0` ist standardmäßig deaktiviert (`AutomaticMonitoring = false`) und vor Freigabe gesondert abzunehmen. Stand und Prüfschritte: [Abnahme 1.5.0](docs/VIEWER-150-ABNAHME.md).

FeRD [#71](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/71) ist für den [bereinigten 1.5.1-Paketumfang](docs/FERD-71-PAKETLIZENZ.md) erledigt. ZUGFeRD 2.6 bleibt eine getrennte Wartungsentscheidung, keine Migration in 1.5.1.

## Ziel und Grenzen

Ein Windows-PC, Microsoft Outlook Classic, ungefähr zehn Eingangsrechnungen monatlich. Dieses Repository umfasst ausschließlich den deutschen Offline-Viewer (**Phase A – funktional umgesetzt & eingefroren, praktische Ziel-PC-Abnahme von v1.5.0 ausstehend**). Das eigenständige lokale GoBD-Archiv (**Belegschmiede**) wurde gemäß [#69](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/69) in ein eigenes Repository ausgelagert: **[Bee-Schmiede-ORG/belegschmiede](https://github.com/Bee-Schmiede-ORG/belegschmiede)**.

Keine eigene Buchhaltung, kein DATEV, kein Docker, kein Webdashboard, kein externer Server, kein Abo oder Lizenzserver, keine Telemetrie. Optionaler Internetzugriff ausschließlich für die manuelle Updateprüfung und den bewusst gewählten Download; Rechnungsanzeige und Validierung funktionieren vollständig offline. Keine echten Rechnungen, personenbezogenen Daten oder Geheimnisse in GitHub.

---

## Phase A – Outlook-Classic-Viewer (Basis bis 1.4.0, historischer Rückfallstand 1.5.0)

Alle Kern- und Komfortfunktionen der ersten Produktphase wurden umgesetzt, in `main` zusammengeführt ([PR #63](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/63) + Nachweis-Doku) und als **`viewer-v1.2.0`**, **`viewer-v1.3.0`** und **`viewer-v1.4.0`** veröffentlicht. Die [1.4.0-Nachweise](docs/VIEWER-RELEASE-ABNAHME.md) bleiben historisch; die praktische Ziel-PC-Abnahme gilt jetzt dem [Stand 1.5.0](docs/VIEWER-150-ABNAHME.md).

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

### Offene Folgeideen & Prüfaufgaben für den Viewer

| Issue | Priorität | Inhalt |
|---|---|---|
| [#64](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/64) | Feature | Viewer: Standard-Ablageordner, intelligente Dateinamen und Outlook-Lesebereich |
| [#66](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/66) | UI/UX | Gesamtes Viewer-Fenster und Outlook-Menüband modernisieren |
| [#67](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/67) | Feature / QA | Mehrere Rechnungen und gemischte Anhänge pro E-Mail sicher darstellen und prüfen |
| [#43](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/43) | P2 | Outlook Classic: Prüfstatus am Lesebereich und sichere Vermerke für HTML-/RTF-Mails |
| [#9](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/9) | P2 | Unabhängiges Sicherheitsreview der Outlook-Viewer-Komponenten *(Archiv-Anteil ausgelagert nach `Bee-Schmiede-ORG/belegschmiede#5`)* |
| [#38](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/38) | Zurückgestellt | Freiwillige lokale automatische Eingangsprüfung (weiterhin bewusst ausgeschlossen; erfordert separate Freigabe) |
| *(optional später)* | – | Echte veraPDF-geprüfte **PDF/A-2b**-Ausgabe für den PDF-Prüfbericht *(umgesetzt über `#78` mit `PDFsharp 6.2.4` MIT und veröffentlicht in `viewer-v1.7.0`)* |

### Feste Sicherheits- und Funktionsgrenzen des Viewers
- **Nur manuelle Verarbeitung:** Weder Maileingang noch Öffnen oder Auswahl einer E-Mail lösen das Einlesen oder Prüfen eines Anhangs aus. **„Rechnung anzeigen“** öffnet die Ansicht; **„Rechnung prüfen“** löst die formale Prüfung nach ausdrücklichem Klick aus.
- Das Outlook-Menüband zeigt nur bereits ermittelte Ergebnisse für dieselbe Mailversion und Anlage (flüchtig im Arbeitsspeicher). Kein stiller Neucheck und keine automatische Änderung von E-Mails.
- Prüfbericht, PDF-, TXT-, CSV- und XML-Export weisen klar darauf hin: Eine formale E-Rechnungsvalidierung ersetzt weder eine Schadsoftwareprüfung (Virenscan) noch eine fachliche/steuerliche Prüfung und stellt kein GoBD-Archiv dar.

---

## Ausgelagertes GoBD-Archiv – Belegschmiede

Die gesamte Archivplanung (ehemals Phase B: `#5`–`#8`, `#10`–`#13`, `#15` sowie der Archiv-Anteil von `#9`) wurde gemäß [#69](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/69) in das eigenständige Repository **[Bee-Schmiede-ORG/belegschmiede](https://github.com/Bee-Schmiede-ORG/belegschmiede)** übertragen.

- **Minimaler lokaler Übergabevertrag:** Der Viewer speichert unveränderte Originaldateien in einen konfigurierbaren lokalen Eingangsordner; Belegschmiede importiert eigenständig. Keine direkte Outlook-Kopplung, keine gemeinsamen Datenbankzugriffe.
- **Unabhängige Produkte:** Getrennte Installer, Produktidentitäten, Versionen (`viewer-v*` hier, `archiv-v*` in Belegschmiede) und Releases.

---

## Installation, Update- und Release-Modell

- **Eigenständiger Viewer:** Der Viewer (`viewer-vX.Y.Z`) läuft vollständig ohne Archiv oder PostgreSQL.
- **Viewer-Installer:** Einziger deutscher Offline-Installer (`viewer-X.Y.Z-setup.exe` + `.sha256`) mit gebündelter privater `jlink`-JRE 21 und Offline-Validatoren; ZIP nur für Entwicklung/Notfälle.
- **Freigabeprinzip:** PR/CI baut und testet, veröffentlicht aber niemals automatisch. Der Betreiber gibt jedes Release explizit frei. Fehlende Authenticode-Signatur wird offen ausgewiesen; der SHA-256-Hash dient der Integritätsprüfung, ersetzt aber keinen unabhängigen Herausgebernachweis.
- **Updatepfad (umgesetzt im Viewer):**
  - Ausschließlich manuelle Abfrage über **„Nach Updates suchen“** im Outlook-Menüband – **keine automatischen HTTP-Hintergrundabfragen** beim Start.
  - Abruf öffentlicher GitHub-Release-Metadaten ohne Anmeldung/Token und ohne Belegdaten; strikte Filterung auf den eigenen Produktpräfix (`viewer-v*`), keine Drafts/Prereleases, keine Fremd-URLs.
  - Bewusster 1-Klick-Updatepfad mit lokaler SHA-256-Verifikation des geladenen Installers; die bisherige Version bleibt lokal als Rückfall erhalten.

## Arbeitsregeln

Ein Issue pro Arbeitsabschnitt, gemeinsam geprüfte Änderungen auf einem Kandidatenbranch bündeln. Lokale Windows-Prüfstrategie und Integrationsregeln stehen in [AGENTS.md](AGENTS.md). Keine automatischen Releases ohne Betreiberfreigabe. Bestehende Komponenten wiederverwenden, klein und pragmatisch bleiben. Tests, Blocker und Abweichungen transparent dokumentieren. Keine echten Rechnungen, Produktionsdaten oder Geheimnisse im Repository.
