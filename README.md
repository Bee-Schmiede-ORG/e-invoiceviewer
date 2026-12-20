# Belegvisier

<img src="docs/branding/bee-schmiede.png" width="72" alt="BEE-SCHMIEDE Original-Logo">

**E-Rechnungen im Blick.**

E-Rechnungen direkt in Outlook anzeigen, verstehen und validieren. Belegvisier ist das Outlook-Classic-Add-in von BEE-SCHMIEDE und ergänzt Belegschmiede (Archiv) und Schlüsselwerk.

[Website (BEE-SCHMIEDE)](https://bee-schmiede.de) · [Aktuelles Release (v1.5.1)](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.1) · [Windows-Anleitung](outlook/classic/WINDOWS-DE.md) · [Validierung](outlook/classic/VALIDIERUNG-DE.md) · [Datenschutz](outlook/classic/PRIVACY.md) · [Sicherheitsstatus](SECURITY-REVIEW.md) · [Roadmap](ROADMAP.md)

---

## Belegvisier 1.5.1

Neuer Name und neues Produkticon. Installation, Einstellungen, Outlook-IDs und Updatekanal bleiben dieselben. Die [Paket- und Lizenzdokumentation](docs/FERD-71-PAKETLIZENZ.md) sowie die [Abnahme und Upgrade-Checkliste](docs/VIEWER-150-ABNAHME.md#belegvisier-151-früherer-entwurf) trennen lokale Tests von noch offenen Outlook- und Freigabeprüfungen.

Der [bereinigte Installer](docs/FERD-71-PAKETLIZENZ.md) erhält alle fünf ZUGFeRD-2.5.2-Profile und enthält nur die benötigten Regeldateien mit Lizenzhinweisen. Belegvisier ist im Wartungsmodus. Die Outlook-Praxisabnahme steht aus.

*Hinweis:* Ein unveröffentlichter Draft-Kandidat **Belegvisier 1.5.2** (Wartung, Review-Härtungen, erweiterte EN-16931-Anzeige, Anlagen, Export-Angleichung und UX-Feinschliff) ist vorbereitet; siehe [CHANGELOG.md](CHANGELOG.md), [Abnahmehinweise](docs/VIEWER-150-ABNAHME.md#belegvisier-152-unveröffentlichter-draft-kandidat) und [SECURITY-REVIEW.md](SECURITY-REVIEW.md). Das veröffentlichte Update bleibt `viewer-v1.5.1`.

## Rückfallstand: E-Rechnungsviewer 1.5.0

**Veröffentlicht mit Betreiberfreigabe.** Die technische Windows-Abnahme des Pakets aus `30f105f` ersetzt keine praktische Outlook-Classic-Abnahme. Installation, Upgrade, Rückfall, Deinstallation, Menüband, native Skalierung und Netzwerkspuren bleiben am Ziel-PC offen.

In 1.5.0 sind Bedienung, Dateinamen und Anhangsauswahl überarbeitet; Rechnungen werden weiterhin ausschließlich nach ausdrücklicher Nutzeraktion verarbeitet. Originale können einzeln bytegleich an einen ausdrücklich gewählten lokalen Ordner übergeben werden. Belegschmiede bleibt eigenständig.

Das Outlook-Menüband bleibt der unterstützte Weg zum Prüfstatus. Eine Erweiterung für den Lesebereich gehört nicht zum Produktumfang. Details und noch ausstehende native Abnahmen: [Abnahme 1.5.0](docs/VIEWER-150-ABNAHME.md).

## Überblick & Funktionen

- **Unterstützte Formate:**
  - **XRechnung** (UBL und CII)
  - **ZUGFeRD 2.5.2 / Factur-X 1.09.2** (alle fünf Profile: *MINIMUM*, *BASIC WL*, *BASIC*, *EN 16931*, *EXTENDED*)
  - Eingebettete XML-/P7M-Rechnungen aus der Upstream-Basis (FatturaPA)
- **Komfortable Anzeige & Zweifenstervergleich:**
  - Strukturierte, übersichtliche Darstellung der Rechnungsdaten direkt im lokalen Viewer (ohne Skripte und ohne externe Ressourcen).
  - Für ZUGFeRD-/Factur-X-PDFs: **Original-PDF gegenüberstellen** – links das seitenweise lokal gerasterte Original-PDF, rechts die ausgelesenen strukturierten Rechnungsdaten.
- **Vollständige Offline-Validierung auf Knopfdruck:**
  - Einziger Offline-Installer inklusive **privater Java-21-Laufzeit (`jlink`, Eclipse Temurin)** ohne Änderungen an `JAVA_HOME` oder `PATH`.
  - Fest gebündelte, SHA-256-geprüfte Prüfwerkzeuge: **KoSIT Validator 1.6.3**, **XRechnung-Regelwerk 2026-08-31** (XRechnung 3.0.2 / EN 16931), **veraPDF 1.30.4** (PDF/A- & Hybrid-Container-Prüfung) sowie die offiziellen **FeRD-2.5.2-Regelprofile**.
- **Verständlicher Prüfbericht & Exporte:**
  - Klare Prüfübersicht je Prüfbereich (*Bestanden*, *Warnungen*, *Fehlgeschlagen*, *Nicht geprüft / technisch unvollständig*, *Nicht zutreffend*) – ohne falsches Grün.
  - Filterbare Detailbefunde nach Schweregrad (*Alle*, *Fehler*, *Warnungen*, *Hinweise*) sowie eindeutige **SHA-256-Bindung** an die Originaldatei.
  - Export als **Standard-PDF**, **CSV** (mit Formelschutz), **TXT** sowie **unveränderte Original-Validator-XMLs**.
- **Originalrechnung & Bericht gemeinsam speichern:**
  - Bytegetreues Speichern der unveränderten Originalrechnung (XML oder vollständiges ZUGFeRD-PDF) – einzeln oder direkt gemeinsam mit dem PDF-Prüfbericht in einem gewählten lokalen Ordner, ohne stilles Überschreiben.
- **Saubere Outlook-Classic-Integration:**
  - Eigener Menüband-Reiter **Belegvisier** (1.5.0: **E-Rechnungen**) mit **Rechnung anzeigen**, **Rechnung prüfen**, aktuellem Prüfstatus, optionalem Prüfvermerk (schreibbar in bearbeitbare Nur-Text-Mails nach Bestätigung bzw. zum Kopieren bei HTML/RTF) sowie **Nach Updates suchen** (SHA-256-geprüftes 1-Klick-Update, ausschließlich auf ausdrücklichen Klick).

---

## Download & Installation (Windows / Outlook Classic)

### Voraussetzungen
- **Windows** mit **Microsoft Outlook Classic** (32-Bit/x86 oder 64-Bit/x64)
- **.NET Framework 4.8** oder neuer
- **Microsoft Edge WebView2 Runtime**
- *Nicht unterstützt:* Neues Outlook für Windows, Outlook im Web, Outlook für Mac und ARM64-Outlook.

### Installation
1. Lade aus dem **[Release v1.5.1](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.1)** den Offline-Einzelinstaller **`viewer-1.5.1-setup.exe`** (und die Prüfsumme **`viewer-1.5.1-setup.exe.sha256`**) herunter.
2. Schließe **Outlook Classic**.
3. Starte **`viewer-1.5.1-setup.exe`** und folge dem deutschen Installationsassistenten.
   - Der Installer erkennt automatisch die installierte Outlook-Architektur (x86/x64) und richtet alle Offline-Prüfkomponenten lokal ein – ohne manuelles Entpacken, ohne Konto und ohne Lizenzschlüssel.
   - *Hinweis:* Der Installer ist aktuell nicht code-signiert; prüfe die SHA-256-Prüfsumme und umgehe keine Windows- oder Office-Sicherheitsrichtlinien.
4. Starte Outlook Classic neu und öffne bei einer Rechnungs-Mail im Reiter **Belegvisier** (1.5.0: **E-Rechnungen**) die Aktion **Rechnung anzeigen** oder **Rechnung prüfen**.

### Aktualisieren, Rückfall & Deinstallation
- **Update:** Im Reiter **Belegvisier** (1.5.0: **E-Rechnungen**) auf **Nach Updates suchen** klicken oder den neuen Installer bei geschlossenem Outlook ausführen. Die vorherige Paketversion bleibt als Rückfall erhalten.
- **Rückfall / Diagnose:** Im Startmenü **BEE-SCHMIEDE Outlook-Einrichtung** öffnen (*Vorherige Version wiederherstellen* oder *Diagnose anzeigen*).
- **Deinstallation:** Outlook schließen und über **Windows → Installierte Apps** entfernen. E-Mails und Anhänge bleiben vollständig unberührt. Lokale Einstellungen sowie Versions- und Validatorpakete werden nicht automatisch gelöscht.

Weitere Details stehen in der ausführlichen [Windows-Anleitung](outlook/classic/WINDOWS-DE.md) und der [Validierungs-Dokumentation](outlook/classic/VALIDIERUNG-DE.md).

---

## Sicherheit, Datenschutz & Abgrenzung

- **Bewusst manuelle Verarbeitung:** Beim Maileingang, beim bloßen Auswählen oder Öffnen einer Nachricht werden **keine Anhänge automatisch eingelesen oder geprüft**. Anzeige und Validierung starten ausschließlich durch ausdrücklichen Klick des Nutzers.
- **Lokal & offline:** Rechnungsdateien werden lokal auf dem eigenen PC verarbeitet und **nicht** an externe Server hochgeladen. Es gibt keine Telemetrie und keine automatischen Hintergrund-Updateabfragen.
- **Abgesicherte Ausführung:** Die PDF-Extraktion und die Java-Validatoren laufen in getrennten, begrenzten Hilfsprozessen mit Zeit-, Speicher- und Ausgabelimits. Die Vorschau nutzt WebView2 im InPrivate-Modus ohne Skripte und ohne externe Ressourcen.
- **Wichtige rechtliche & fachliche Grenzen:**
  - Eine formale E-Rechnungsvalidierung ersetzt **keinen Virenscan**, **keine Prüfung auf Echtheit/Signaturen** und **keine fachliche oder steuerliche Rechnungsprüfung**.
  - Dieser Viewer ist **kein GoBD-Archivsystem**. Originalrechnungen müssen weiterhin ordnungsgemäß und unverändert aufbewahrt werden. Das eigenständige Archiv [Belegschmiede](https://github.com/Bee-Schmiede-ORG/belegschmiede) ist ein separates Produkt.

Weitere Nachweise und Hinweise: [Datenschutz (Outlook)](outlook/classic/PRIVACY.md) · [Sicherheitsbewertung](SECURITY-REVIEW.md) · [Sicherheitsmeldungen](SECURITY.md)

---

## Dokumentation im Repository

| Dokument | Inhalt |
| --- | --- |
| [outlook/classic/WINDOWS-DE.md](outlook/classic/WINDOWS-DE.md) | Ausführliche deutsche Installations-, Nutzungs- und Rückfall-Anleitung |
| [outlook/classic/VALIDIERUNG-DE.md](outlook/classic/VALIDIERUNG-DE.md) | Erklärung der lokalen Prüfwerkzeuge, Profile und Berichtsinhalte |
| [docs/validation/RULE-INVENTORY.md](docs/validation/RULE-INVENTORY.md) | Offizieller Regelkatalog, Quellen und Abdeckungsmatrix (KoSIT, CEN, FeRD 2.5.2) |
| [docs/VALIDATION-RULE-MAINTENANCE.md](docs/VALIDATION-RULE-MAINTENANCE.md) | Wartung, Versionsüberwachung und Aktualisierung der Prüfregeln |
| [docs/OUTLOOK-TESTCHECKLISTE.md](docs/OUTLOOK-TESTCHECKLISTE.md) | Praktische Windows-/Outlook-Testcheckliste |
| [SECURITY-REVIEW.md](SECURITY-REVIEW.md) | Sicherheitsreview, Defender-/WebView2-Nachweise und Abnahmekriterien |
| [ROADMAP.md](ROADMAP.md) | Produkt-Roadmap (Viewer & geplante GoBD-/PostgreSQL-Archivphase) |

---

## Entwicklung & Build

### Outlook-Classic-Viewer (Windows)
Voraussetzungen: Windows mit .NET Framework 4.8 SDK / `msbuild`, Python 3 und für den Einzelinstaller NSIS.

```powershell
python outlook/classic/scripts/build.py
```

Der Build kompiliert das Add-in und den Viewer für x86/x64, führt die automatisierten Tests aus und erstellt das Windows-Paket. Der Einzelinstaller (`viewer-*-setup.exe`) inklusive gebündelter `jlink`-JRE 21 und Offline-Validatoren wird in der GitHub-Actions-Pipeline ([`.github/workflows/outlook-viewer.yml`](.github/workflows/outlook-viewer.yml)) über NSIS erzeugt.

### Upstream-Komponenten (Thunderbird & Android)
Dieses Repository enthält weiterhin den Quellcode der ursprünglichen Thunderbird-Erweiterung und der Android-App aus dem Upstream-Projekt. Für die Thunderbird-Tests (Node.js 22+ und Python 3):

```powershell
npm test
npm run build
```

---

## Herkunft, Lizenzen & Drittanbieter

- **Ursprungsprojekt:** Dieser Fork basiert auf **[e-Invoice Viewer](https://github.com/ghedy/e-invoiceviewer)** von **Edoardo Ghedina** ([quadra.acortina.it](https://quadra.acortina.it) · [GitHub](https://github.com/ghedy)) für Thunderbird, Outlook Classic und Android.
- **Lizenz des eigenen Codes:** [ISC-Lizenz](LICENSE).
- **Drittanbieter-Komponenten & Lizenzen:**
  - **KoSIT Validator 1.6.3** (Apache-2.0, enthält Saxon-HE unter MPL-2.0) & **XRechnung-Regelwerk 2026-08-31**
  - **veraPDF 1.30.4** (MPL-2.0 / GPL-3.0-or-later)
  - **FeRD ZUGFeRD 2.5.2 / Factur-X 1.09.2** (30 unveränderte technische Laufzeitdateien; kein FeRD-Infopaket)
  - **Eclipse Temurin Java 21 (`jlink`)** (GPLv2 mit Classpath Exception)
  - **PdfPig** (Apache-2.0), **Microsoft Edge WebView2 SDK** sowie **AssoSoftware-Stylesheet** (eigene Nutzungsbedingungen)
  - Vollständige Nachweise und Lizenztexte: [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) und [outlook/classic/THIRD_PARTY_NOTICES.md](outlook/classic/THIRD_PARTY_NOTICES.md).

Keine offizielle Partnerschaft oder Zugehörigkeit zu Microsoft, KoSIT, FeRD, AssoSoftware oder Thunderbird.
