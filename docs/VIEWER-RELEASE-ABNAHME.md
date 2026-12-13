# Freigabe- und Abnahmestatus: BEE-SCHMIEDE E-Rechnung 1.4.0

> Historischer Nachweis für 1.4.0. Der veröffentlichte aktuelle Stand ist 1.5.0; maßgeblich sind [W1–W7](VIEWER-150-ABNAHME.md).

**Stand:** 10.12.2026 · **Veröffentlichtes Release:** [`viewer-v1.4.0`](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.4.0) (Commit `c69213c8a473cc1df04aa12565116bc2ce27b201`)

Dieses Dokument trennt transparent zwischen **automatisiert in CI geprüften Nachweisen**, **historischen 1.2.0-Auditbelegen** und der **noch ausstehenden praktischen Endabnahme von Version 1.4.0 auf einem echten Windows-Zielrechner mit Outlook Classic**.

---

## 1. Belegte CI- und Build-Nachweise (Version 1.4.0)

- **Windows-CI ([Lauf 48601245404](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48601245404)):** alle drei Jobs grün (`outlook-package`, `single-setup`, `candidate-defender`).
- **Veröffentlichter Offline-Einzelinstaller:**
  - `viewer-1.4.0-setup.exe` (90.095.149 Bytes), SHA-256: `98af8046193d15b27abcc5e1d1439f377dbdeb4cce70abb788c2feace483e33b`
  - `viewer-1.4.0-setup.exe.sha256`, SHA-256: `8cdac5218b4f36251ef254661eb9b1c415ea553624274be638dc76b76f21c04d`
- **Gebündelter Offline-Umfang (seit 1.3.0 / 1.4.0):**
  - Private Java-21-Laufzeit (`jlink`, Eclipse Temurin) ohne Änderung an `JAVA_HOME` oder `PATH`.
  - Fest gebündelte, SHA-256-verifizierte Prüfwerkzeuge: KoSIT Validator 1.6.3, XRechnung-Konfiguration `2026-08-31`, veraPDF 1.30.4 (`cli-1.30.4.jar`) und FeRD `ZUGFeRD_2.5.2_DE.zip` (alle fünf Profile). Mustang bleibt deaktiviert.
  - Keine automatischen HTTP-Hintergrundabfragen nach Updates; „Nach Updates suchen“ arbeitet ausschließlich auf ausdrücklichen Klick mit SHA-256-Prüfung.
  - Verständliche Prüfübersicht mit Schweregradfilter, SHA-256-Bindung, Standard-PDF-/CSV-/TXT-/Validator-XML-Export sowie gemeinsames Speichern von Originalrechnung und PDF-Prüfbericht (`#51`, `#62`).
- **Signaturstatus:** Der Installer ist **nicht Authenticode-signiert**. Windows SmartScreen kann daher eine Warnung vor unbekanntem Herausgeber anzeigen. Die SHA-256-Prüfsumme prüft die Dateiintegrität, ersetzt aber keinen unabhängigen Herausgebernachweis.

---

## 2. Übernommene Basis-Audits (Stand 1.2.0)

- **WebView2-Netzwerkaudit ([Lauf 48570992048](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48570992048/job/149238654733)):** Die zuvor beobachtete Verbindung von `msedgewebview2.exe` trat ausschließlich in der leeren Startphase ohne Rechnung auf (`config.edge.skype.com` – Microsoft-Edge-Konfigurationsdienst). In beiden Rechnungsanzeigephasen mit synthetischem Marker wurden `0` HTTP-Jobs und `0` übertragene TLS-Bytes protokolliert. Das ist keine pauschale Garantie für alle künftigen WebView2-Versionen von Microsoft; Einzelheiten siehe [SECURITY-REVIEW.md](../SECURITY-REVIEW.md).
- **Defender-Echtzeitscan ([Lauf 48571260412](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48571260412/job/149239601733)):** Kein Fund am 1.2.0-Setup, entpackten Komponenten und nativem Paket bei aktivem Echtzeitschutz. Für 1.4.0 lief zusätzlich der CI-Defender-Job `candidate-defender` im Lauf `48601245404` ohne Fund.
- **Frühere Betreiber-Rückmeldung (1.2.0):** Grundfunktion in Outlook Classic, Upgrade/Rückfall (1.1.5 ↔ 1.2.0) und eine eigene Netzprüfung wurden vom Betreiber positiv gemeldet, jedoch ohne detailliertes Testprotokoll für den finalen 1.4.0-Build.

---

## 3. Noch offen: Praktische Ziel-PC-Abnahme für Version 1.4.0

Die GitHub-Actions-CI startet kein echtes Microsoft Outlook Classic. Vor dem Übergang in Phase B (GoBD-Archiv) steht daher noch die dokumentierte praktische Abnahme von **`viewer-1.4.0-setup.exe`** auf einem echten Windows-PC mit Outlook Classic anhand der [OUTLOOK-TESTCHECKLISTE.md](OUTLOOK-TESTCHECKLISTE.md) aus (ausschließlich mit synthetischen Rechnungen und aktivem Windows-Schutz):

- [ ] **Installation & Defender am Ziel-PC:** `viewer-1.4.0-setup.exe` per SHA-256 verifizieren, mit aktivem Microsoft Defender installieren (Outlook vorher schließen), saubere Bitness-Erkennung prüfen.
- [ ] **Manuelle Verarbeitung:** Mail mit Rechnungsanhang empfangen/auswählen/öffnen – sicherstellen, dass nichts automatisch gelesen, geprüft oder verändert wird.
- [ ] **Anzeige & Zweifenstervergleich:** Synthetische XRechnung (UBL/CII) und ZUGFeRD-PDF im Reiter **E-Rechnungen → Rechnung anzeigen** öffnen, Original-PDF gegenüberstellen und blättern.
- [ ] **Offline-Validierung (ohne Internet / ohne System-Java):** **Rechnung prüfen** für gültige und fehlerhafte XRechnung sowie ZUGFeRD-PDF ausführen; Prüfübersicht, Schweregradfilter und SHA-256 prüfen.
- [ ] **Exporte & gemeinsames Speichern:** Standard-PDF, CSV, TXT, Validator-XML sowie **Rechnung & Prüfbericht speichern …** testen; Originalhash vor/nach Export vergleichen und Kollisionsschutz (kein stilles Überschreiben) prüfen.
- [ ] **Rückfall & Deinstallation:** **BEE-SCHMIEDE Outlook-Einrichtung** (Diagnose / Vorherige Version wiederherstellen) und Deinstallation/Neuinstallation prüfen.

---

## 4. Bewusste Abgrenzung von Version 1.4.0

- Rein manuelle Verarbeitung auf ausdrücklichen Klick; **#38** (automatische Eingangsprüfung) bleibt zurückgestellt.
- **#43** (Prüfstatus direkt am Lesebereich / HTML- & RTF-Vermerke) bleibt als spätere Komfortidee offen.
- **Keine GoBD-Archivierung** und kein Virenscan-Ersatz; das eigenständige PostgreSQL-/GoBD-Archiv (Phase B, `#5–#13, #15`) startet erst nach dieser praktischen Abnahme.
