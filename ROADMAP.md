# Roadmap – Windows E-Rechnungsviewer und Archiv

Stand: 10.12.2026. Viewer-Kandidat 1.1.0 ist gebaut, aber nicht gemergt, praktisch abgenommen oder veröffentlicht. Die PRs und Issues unten trennen Implementierung, CI und Freigabe.

## Ziel und Grenzen

Ein Windows-PC, Outlook Classic, ungefähr zehn Eingangsrechnungen monatlich. Zuerst ein deutscher Offline-Viewer, später ein unabhängiges lokales Archiv. Keine eigene Buchhaltung, kein DATEV, kein Docker, kein Webdashboard, kein externer Server, kein Abo oder Lizenzserver. Keine Telemetrie. Optionaler Internetzugriff ausschließlich für die Updateprüfung und den bewusst gewählten Download; Rechnungsanzeige und Archivbetrieb bleiben offline möglich. Keine echten Rechnungen, personenbezogenen Daten oder Geheimnisse in GitHub.

## Phase A – Viewer-Kandidat und Freigabe

| Issue | PRs | Stand am Kandidaten | Praktisch noch offen |
|---|---|---|---|
| [#1](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/1) | [#17](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/17) | Bestandsaufnahme und Lizenzinventar dokumentiert | Ziel-Office und Baseline protokollieren |
| [#2](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/2) | [#18](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/18) | Deutscher Outlook-Einstieg, Anhangübergabe und separater Viewer | Echter Outlook-Start, Menüs, Anhänge, Last und Shutdown |
| [#3](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/3) | [#19](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/19) | UBL/CII und Gutschriften lokal dargestellt | Beträge, Preisbasis, Währung und Druck |
| [#4](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/4) | [#20](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/20) | Hybrid-PDF und strukturiertes CII; Original erhalten | Weitere Container/Profile und PDF-Ressourcengrenzen |
| [#14](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/14) | [#21](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/21) | Viewer-Basis, Entwicklungs-ZIP und freiwilliger Updatehinweis | Offline/Update/Rückfall und gesonderte Release-Freigabe |
| [#22](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/22) | [#25](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/25) (Draft) | Original bytegleich speichern, ohne Überschreiben | Dialog, Abbruch, Auswahl und Dateirechte |
| [#26](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/26) | [#28](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/28) (Draft), [#29](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/29) | Classic-Erkennung per Registry/PE, Buildanzeige und deutsche Oberfläche | Tatsächliche Office-Matrix und Startstabilität |
| [#23](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/23) | [#30](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/30), Zeilenumbruchkorrektur in [#31](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/31) | PDF-Text neben den strukturierten Daten, Layout separat; kein Gleichheitsnachweis | Scan, abweichende Werte, Skalierung und Druck |
| [#24](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/24) | [#31](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/31) | Optionale Offline-Regelprüfung über separat eingerichtete Java-/KoSIT-/Mustang-Werkzeuge | Einrichtung und Prüfbericht am Windows-Zielrechner |
| [#27](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/27) | [#32](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/32) | Einzelne deutsche Setup-EXE mit Bitness-Auswahl, Rückfall und Entfernung | Erstinstallation, Upgrade, Rückfall und Deinstallation |

**PR-Stapel:** Roadmap [#16](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/16) separat; für den Viewer [#17](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/17) → [#18](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/18) → [#19](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/19) → [#20](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/20) → [#21](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/21) → [#25](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/25) → [#28](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/28) → [#29](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/29) → [#30](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/30) → [#31](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/31) → [#32](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/32). Alle offen; niemand soll PRs automatisch mergen oder unfertige Issues schließen.

**Belegter Kandidat:** Quellstand `55bcbd0c2afe54574497f6c81430921995efdcb1`, [Einzelsetup 1.1.0 mit SHA-256](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100924/artifacts/16402105861), [Windows-CI 48537100924](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100924). 34 portable XML/PDF/Update-/Berichtsprüfungen, 16 native Engine-Tests, acht Erkennungschecks je Architektur, jeweils sechs Handoff-Tests sowie WebView2-Vorschau x86 und x64. [JavaScript-/XPI-CI](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100842): 18 Tests. Der Windows-Runner hatte kein Outlook Classic; die Probe endete mit Status 2, ohne Registrierung. Es wurde keine echte Office-Installation getestet.

**Freigabeschranke:** Die [Outlook-Testcheckliste](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/blob/feat/issue-27-single-setup/docs/OUTLOOK-TESTCHECKLISTE.md) am echten Outlook Classic abarbeiten, blockierende Befunde klären, Herausgebersignatur bzw. unsignierten Status bewerten und Veröffentlichung separat freigeben. Die EXE ist ein unsignierter CI-Prüfkandidat, kein Release. Viewer bleibt unabhängig vom Archiv.

## Phase B – unabhängig davon das Archiv

| Reihenfolge | Issue | Ergebnis |
|---|---|---|
| B1 | [#5](../../issues/5), [#11](../../issues/11) | GoBD-Abnahmematrix und Speicherstadt-Bausteine/Lizenzentscheidung; parallel möglich, Ergebnisse abgleichen |
| B2 | [#6](../../issues/6) | Nativer PostgreSQL-Dienst auf Windows; automatischer Ordnerimport, bytea, Original/Index/Journal atomar |
| B3 | [#7](../../issues/7) | DB-Rollen, Aufbewahrungssperren, Integritätskontrollen, Journal |
| B4 | [#8](../../issues/8) | Versionierte Sicherung, USB und Restore |
| B5 | [#12](../../issues/12) | Z1/Z2/Z3-Prüfzugriff und softwareunabhängiger Prüfungsexport |
| B6 | [#13](../../issues/13) | PC-Wechsel, vollständiges Restore-Paket und offener Gesamtexport, Software-Ausstieg |
| B7 | [#15](../../issues/15) | Altbestandsimport 2025/2026 und weitere Jahre; technisch nach #6/#7 möglich |
| B8 | [#9](../../issues/9) | Unabhängige Gesamtsicherheitsprüfung |
| B9 | [#10](../../issues/10) | Separater Archiv-Installer, sichere Updates und Endabnahme |

**Meilenstein B:** nachgewiesene Erfüllung der einschlägigen Anforderungen im vorgesehenen dokumentierten Betrieb anhand #5; keine gesetzlich nicht erforderliche Zertifizierung verlangen. Keine Freigabe mit offenen Pflichtanforderungen, ungetestetem Restore oder kritischen/hohen Sicherheitsbefunden. Keine vollständige Portierung von belegt; AGPL-/ISC-Entscheidung vor Codeübernahme.

Altbestand: vorhandene XML, Hybrid-PDF und gewöhnliche PDF-Rechnungen sowie relevante Begleitunterlagen unverändert übernehmen; Quelldateien/Mails nicht löschen. Historischen Eingang und tatsächlichen Importzeitpunkt getrennt dokumentieren, keine Rückdatierung. Abgleich gegen Buchführung und Importbericht je Jahr. Fehlende Originale/Fehler sichtbar machen.

## Freigabeumfang der ersten öffentlichen Viewer-Version

Produktname: **BEE-SCHMIEDE E-Rechnung**. Der erste öffentliche Download bleibt gesperrt, bis vollständige Hybridprüfung und die praktische Netz-/Outlook-Abnahme belegt sind. [Konkrete Freigabeschranken](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/blob/review/viewer-1.1.4-release-gates/docs/VIEWER-RELEASE-ABNAHME.md) und [Testkandidat #52](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/52). Neben #38 bleiben der Lesebereich #43 und der gemeinsame Export #51 ausdrücklich außerhalb von V1.


- **Nur manuelle Verarbeitung.** Weder Maileingang noch Öffnen oder Auswahl einer E-Mail lösen das Einlesen oder Prüfen eines Anhangs aus. **„Rechnung anzeigen“** öffnet die Ansicht; **„Rechnung prüfen“** löst die formale Prüfung nach ausdrücklichem Klick aus.
- Das Outlook-Menüband darf das bereits ermittelte Ergebnis für dieselbe Mailversion und dieselbe Anlage anzeigen. Kein stiller Neucheck und keine automatische Änderung von E-Mails. Berichte werden lokal erstellt und nur auf Nutzeraktion exportiert.
- **[#38](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/38) ist zurückgestellt und nicht Bestandteil der ersten öffentlichen Version.** Diese Entscheidung bleibt auch nach bestandener manueller Sicherheitsabnahme bestehen; spätere Aufnahme erfordert eine neue Freigabe. Die Schutzmaßnahmen aus [#34](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/34) und die praktische Windows-Abnahme bleiben Pflicht.
- Prüfbericht, TXT-, PDF- und CSV-Ausgabe weisen darauf hin: Eine formale E-Rechnungsvalidierung ersetzt keine Prüfung auf Schadsoftware.

## Installation und Release-Modell

- Zwei eigenständige Produkte, getrennte Produktidentitäten und Versionsstände, ein Repository. Viewer läuft ohne Archiv/DB. Archiv läuft ohne Outlook/Viewer.
- Viewer: einzelne Setup-EXE zum Doppelklick; ZIP nur für Entwicklung/Notfälle. Tags `viewer-vX.Y.Z` erst nach Freigabe. Archiv später separat, Tags `archiv-vX.Y.Z`. Keine gemeinsame Installation als Pflicht.
- Natives PostgreSQL nur lokal, getrennte Rollen/Konten, dokumentierter Installationsschritt. Kein ungefragtes Verändern fremder DB-Instanzen.
- PR/CI darf bauen und testen, aber niemals allein durch Merge veröffentlichen oder beim Anwender installieren. Betreiber gibt jedes Release explizit frei. Versionierte unverwechselbare Installer-Assets, SHA-256, Release Notes, Installations-/Upgradeanleitung; frühere stabile Versionen als Rückfalloption erhalten. Authenticode-Signierung prüfen; fehlende Signatur offen ausweisen. Hash aus demselben Release ist kein unabhängiger Herausgebernachweis.
- Öffentliche GitHub Releases sind der Downloadkanal. Kein Konto, Git, gh oder eigener Server beim Anwender erforderlich. Erster Installer kann auch direkt übergeben werden. Keine automatische Installation, keine Hintergrunddownloads ausführbarer Dateien.
- Viewer-Upgrade: Outlook schließen, bestehendes Add-in sauber aktualisieren, Einstellungen und Mails erhalten; Upgrade und Rückfall testen.
- Archiv-Upgrade: Import pausieren, konsistentes verifiziertes Backup vor Schemaänderung, versionsgeführte Migration, kontrollierter Wiederanlauf. Fehler/Rückfall über kompatible Version oder getesteten Restore; kein blindes Downgrade der DB. PostgreSQL-Major-Upgrades gesondert planen. Keine Löschung des Archivs bei Deinstallation.

## Updateanzeige für Anwender ohne GitHub

Teil von #14, später in #10 für Archiv wiederverwenden.

- Menü „Nach Updates suchen“ und Versionsanzeige. Optionale, deaktivierbare Hintergrundprüfung höchstens einmal täglich, standardmäßig keine Hintergrundabfrage ohne Zustimmung. Keine Blockade des Outlook-UI-Threads oder der Offline-Funktionen; kurze Timeouts, Fehler still im Hintergrund bzw. verständlich bei manueller Abfrage, Rate-Limits beachten, Ergebnis lokal zwischenspeichern.
- Öffentliche HTTPS-API: https://api.github.com/repos/Bee-Schmiede-ORG/e-invoiceviewer/releases (Dokumentation: https://docs.github.com/en/rest/releases/releases). Keine Anmeldung/Tokens. Nur stabile, veröffentlichte Releases mit exakt passendem Produktpräfix und gültiger numerischer Versionskennung vergleichen; keine Drafts/Prereleases, keine fremden Produkt-/Upstream-Releases; Pagination bzw. bounded Suche berücksichtigen. Nicht global /releases/latest verwenden, da beide Produkte getrennte Versionsreihen haben.
- Bei neuer Version: installierte/verfügbare Version, kurze Neuerungen als sicherer Text, „Update herunterladen“ (offizielle GitHub-Release-Seite im Standardbrowser öffnen), „Später“. Nur bekannte Repository-/HTTPS-Ziele zulassen, keine beliebigen Links aus Release-Text ausführen. Kein automatischer Download/Start von EXE/MSI, keine Erhöhung von Rechten. Nutzer startet Installer bewusst. Optional lokale Prüfung der veröffentlichten SHA-256 und bei signierten Paketen Authenticode-Herausgeber prüfen; keine Umgehung von Windows-Sicherheitswarnungen. Kein eigener Updater-Dienst.
- Nur Update-Metadaten abrufen; keine Rechnungs-/Archivdaten, Gerätekennung oder Nutzungsstatistik senden. GitHub erhält bei der Anfrage technisch übliche Verbindungsdaten (z.B. IP). Offline-/Deaktiviert-Modus bleibt vollständig nutzbar.
- Tests: neuere/gleiche/ältere Version, falsches Produkt, Prerelease, ungültiges Tag, leere Liste, HTTP-Fehler/Rate-Limit, Timeout/offline, deaktivierte Hintergrundprüfung, nicht blockierender Outlook-Start, sicherer Downloadlink. Keine Updateprüfung gegen fremde Quellen. GitHub-Ausfall blockiert niemals lokale Funktionen.

## Sicherung, Prüfung, Ausstieg

Monatliche verschlüsselte USB-Kopie (rotierende getrennte Medien empfohlen), unabhängig vom alten Rechner wiederherstellbar, plus zeitnahe versionierte Sicherung gemäß #5/#8. Technisches Restore-Paket und offener Gesamtexport desselben Archivstands, Schlüssel getrennt aufbewahren. Originale, Journal, Index, Konfiguration, Versions-/Installationsinformationen und Integritätsnachweis enthalten. Finanzamt erhält separaten zweckgebundenen Prüfexport, keine privaten Backups. Z1/Z2/Z3, Systemwechsel, Fristen und Fortbestand der Auswertbarkeit nach #5/#12/#13 sicherstellen. Keine automatische Löschung. 

## Arbeitsregeln für AGI

Ein Issue pro Arbeitsabschnitt, eigener Branch und separater PR. Abhängige Änderungen auf den dokumentierten Vorgängerstand setzen und den Stapel in Reihenfolge prüfen. Keine automatischen Merges/Releases. Jetzt steht die praktische Viewer-Abnahme an; Phase B erst nach separater Betreiberfreigabe. Bestehende Komponenten wiederverwenden, klein und pragmatisch bleiben. Tests, Blocker und Abweichungen im PR dokumentieren. Keine Produktionsdaten oder unfreigegebenen Deployments. Roadmap nur bei bewusst abgestimmter Scope-Änderung aktualisieren; detaillierte Abnahmen stehen in den Issues.
