# Roadmap – Windows E-Rechnungsviewer und Archiv

Stand: 10.12.2026. Beschlossene Zielrichtung, keine Aussage über bereits implementierte Funktionen. Produktnamen und Versionsnummern sind vorläufig. Details und Abnahmen stehen in den verlinkten Issues.

## Ziel und Grenzen

Ein Windows-PC, Outlook Classic, ungefähr zehn Eingangsrechnungen monatlich. Zuerst ein deutscher Offline-Viewer, später ein unabhängiges lokales Archiv. Keine eigene Buchhaltung, kein DATEV, kein Docker, kein Webdashboard, kein externer Server, kein Abo oder Lizenzserver. Keine Telemetrie. Optionaler Internetzugriff ausschließlich für die Updateprüfung und den bewusst gewählten Download; Rechnungsanzeige und Archivbetrieb bleiben offline möglich. Keine echten Rechnungen, personenbezogenen Daten oder Geheimnisse in GitHub.

## Phase A – zuerst den Viewer ausliefern

| Reihenfolge | Issue | Ergebnis |
|---|---|---|
| A1 | [#1](../../issues/1) | Ist-Stand, Lizenz, reproduzierbarer Windows-Build |
| A2 | [#2](../../issues/2) | Stabile Outlook-Classic-Integration, deutsche UI |
| A3 | [#3](../../issues/3) | XRechnung UBL/CII |
| A4 | [#4](../../issues/4) | ZUGFeRD/Factur-X |
| A5 | [#14](../../issues/14) | Eigenständiger Installer, Viewer-Sicherheitsprüfung, Windows-E2E, Updatehinweis und erster Release |

**Meilenstein A:** freigegebener Viewer-Installer für Outlook Classic, ohne Archiv oder PostgreSQL. Kein Start der Archivimplementierung erforderlich. Nutzer kann Rechnungen anzeigen und drucken. Originale bis zur Archivfreigabe weiterhin unverändert sichern, einschließlich relevanter Begleitunterlagen. Fehlende echte Windows-/Outlook-Abnahme ist Freigabeblocker.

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

## Installation und Release-Modell

- Zwei eigenständige Produkte, getrennte Produktidentitäten und Versionsstände, ein Repository. Viewer läuft ohne Archiv/DB. Archiv läuft ohne Outlook/Viewer.
- Viewer-Installer (MSI oder EXE nach vorhandener Technik), Tags `viewer-vX.Y.Z`; Archiv-Installer, Tags `archiv-vX.Y.Z`. Keine gemeinsame Installation als Pflicht.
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

Ein Issue pro Session, Branch vom aktuellen main und separater PR, keine automatischen Merges/Releases. Abhängigkeiten erst nach Review/Merge abarbeiten. Zuerst ausschließlich #1, dann A2–A5 in Reihenfolge; Phase B erst nach Betreiberfreigabe beginnen. Bestehende Komponenten wiederverwenden, klein und pragmatisch bleiben. Tests, Blocker und Abweichungen im PR dokumentieren. Keine Produktionsdaten oder unfreigegebenen Deployments. Roadmap nur bei bewusst abgestimmter Scope-Änderung aktualisieren; detaillierte Abnahmen stehen in den Issues.
