# Issue #1: Bestandsaufnahme für den deutschen Outlook-Classic-Viewer

Stand: 10.12.2026 · Basis: [main `222415ef3329b9312093ab5ab4b3c739a897b471`](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/commit/222415ef3329b9312093ab5ab4b3c739a897b471) · [Issue #1](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/1)

## Ergebnis und Grenzen

**Die vorhandene Outlook-Integration ist die Basis.** COM-Brücke, lokaler Viewer-Prozess, Paketierung und vorhandene Tests lassen sich weiterverwenden. Erweiterungspunkte sind die deutsche Oberfläche, Erkennung/Rendering von UBL und CII sowie das Auslesen von Hybrid-PDF. Es gibt keinen belegten Anlass, COM, Viewer oder Installergrundlage neu zu schreiben.

Gelesen: Issues #1–#15 sowie `ROADMAP.md` aus [PR #16](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/16), Head `3aa27758a3179220406d60572627cc1cae1e4421`. Die Roadmap war beim Start noch nicht auf `main`; die Bestandsaufnahme verzweigt trotzdem vom aktuellen `main` und übernimmt weder die Roadmap noch deren Branch. Reihenfolge unverändert: **#1 → #2 → #3 → #4 → #14**. Kein Feature implementiert, kein Archiv, kein PostgreSQL, kein Docker, kein Server, keine Änderungen an Thunderbird/Android.

Der Fork-Stand stimmt mit dem überprüften Upstream-HEAD überein. Das Outlook-Verzeichnis ist gegenüber dem gepellten [Upstream-Tag `outlook-v0.1.7`](https://github.com/ghedy/e-invoiceviewer/releases/tag/outlook-v0.1.7) (`d3bccf429b76f301bd2698a8e6cc35e58b659e38`) unverändert. Das hilft bei der Herkunft, ersetzt aber keinen eigenen frischen Windows-Build.

## Architektur, Stabilität und Wiederverwendung

| Baustein | Heute | Weiterverwenden / offen |
|---|---|---|
| [COM/Ribbon](../outlook/classic/src/Addin.cs) | C#/.NET Framework; explizite COM-Schnittstellen für Lebenszyklus und Ribbon. Explorer und Mail-Inspector lesen beim Klick den aktuellen Mail-Kontext. Verarbeitung wird an einen separaten Prozess übergeben; Anhänge werden vorher über Outlook/COM eingesammelt. | Brücke klein halten; keine PDF/XML-Parser oder WebView2 in Outlook laden. Einsammeln ist noch synchron im Klickpfad: bei großen oder nicht lokal geladenen Anhängen sowie Exchange und mehreren Fenstern real prüfen. |
| [Job-Übergabe](../outlook/classic/src/BridgeSupport.cs) / [Preview](../outlook/classic/src/Preview.cs) | Lokale Tempdateien und JSON-Manifest; Vorschau kann unabhängig von Outlook mit einer Datei gestartet werden. Temporäres Aufräumen ist nicht absolut, etwa nach Prozessabbruch oder gesperrten Dateien. | Einen Eingang für Mail-Anhänge und manuelle Dateien behalten; Dateityp und Größe begrenzen, Fehler sauber anzeigen und Tempdateien/Diagnose ohne Rechnungsinhalte prüfen. Kein Cloud-Dienst. |
| [Parser und Rendering](../outlook/classic/src/InvoiceEngine.cs) / [Viewer](../outlook/classic/src/ViewerForm.cs) | Italienische FatturaPA (XML/P7M und eingebettete XML-Anhänge); AssoSoftware-XSLT über .NET. WinForms/WebView2, Drucken, Auswahl mehrerer Rechnungen. Skripte und Hostobjekte abgeschaltet, lokale Navigation begrenzt, CSP. | Vorschaufenster und Druck behalten. Nur Format-Erkennung und Renderer ergänzen. Eingebettete PDFs in FatturaPA sind nicht die heutige Unterstützung für ZUGFeRD-Mail-PDFs. Viewer ist kein Signatur-, Steuer- oder Malware-Prüfer. |
| [Setup](../outlook/classic/src/Setup.cs) | `OutlookSetup.exe` aus entpacktem ZIP; schreibt HKCU-CodeBase, ProgID `Ghedy.EInvoiceViewer.Outlook`, CLSID und Outlook-`LoadBehavior=3` in passender Registry-Ansicht. Erfordert geschlossenes Outlook, verweigert anderen bestehenden CodeBase-Pfad. | Für #14 Produktidentität bewusst entscheiden: separate Fork-Identität für Parallelbetrieb oder klarer getesteter Migrationspfad, kein stilles Überschreiben des Upstream-Add-ins. Installation, Upgrade, Rückfall und Entfernung prüfen. |

Der [Upstream-Bericht](../outlook/classic/README.md) nennt einen Outlook-Startabsturz in 0.1.2; die genaue Ursache ist nicht bestätigt. Seit 0.1.3 gibt es explizite COM-Schnittstellen und den getrennten Viewer-Prozess. Der Autor berichtete erfolgreichen Start und Rechnungsanzeige auf seiner Outlook-Classic-x64-Installation, keine allgemeine Freigabe. Outlooks Sperrmechanismus nicht umgehen. Für #2: kalter Start, wiederholtes Schließen/Öffnen, Explorer/Inspector, deutsche Lieferanten ohne italienischen PEC-Default, mehrere Nachrichten/Fenster, fehlende Anhänge und Diagnose/Rückbau. Ein Absenderfilter ist keine Authentifizierung. [Microsoft: COM vs. neues Outlook](https://learn.microsoft.com/microsoft-365-apps/outlook/get-started/migrate-com-to-web-addins).

## Windows-Build, Installer und Abhängigkeiten

- Laufzeit laut Projekt: Outlook **Classic** auf Windows, .NET Framework 4.8 oder höher und Microsoft Edge WebView2 Runtime. Maßgeblich ist Office-/Outlook-Bitness, nicht die Bitness des Betriebssystems. Neues Outlook, Web und Mac sind nicht Ziel.
- [Buildskript](../outlook/classic/scripts/build.py) nutzt Python 3 und Windows-`csc.exe` unter `%WINDIR%\\Microsoft.NET\\Framework[64]\\v4.0.30319`. Es baut eine AnyCPU-COM-DLL und pro Architektur eigene EXEs und Loader. Der [SDK-Lock](../outlook/classic/webview2-lock.json) pinnt Microsoft.Web.WebView2 `1.0.4258.31` per URL und SHA-256. Der Build benötigt beim ersten Lauf Zugang zum Paket oder den geprüften lokalen Cache; der Viewer braucht keinen Rechnungs-Upload. Der Runtime-Installer ist nicht im ZIP. [Microsoft: WebView2-Verteilung](https://learn.microsoft.com/microsoft-edge/webview2/concepts/distribution).
- Erzeugt ZIP und SHA-256, kein vollständiger MSI/EXE-Produktinstaller. Ein vorhandenes ZIP samt Prüfsumme ist kein Beleg für bitidentische Neubauten oder Authenticode-Signierung. #14 soll vorhandene Setup-Logik nutzen, Voraussetzungen und Herausgeber prüfen und den vereinbarten manuellen Updatepfad getrennt abnehmen.
- Auf geeignetem Windows aus dem Repo-Stamm ausführen, anschließend echte Outlook-Classic-Abnahme mit synthetischen Rechnungen:
  ```powershell
  python outlook/classic/scripts/build.py
  python outlook/classic/scripts/test_handoff.py
  python outlook/classic/scripts/test_preview.py x64
  python outlook/classic/scripts/test_preview.py x86
  ```
  Der Buildskriptlauf enthält InvoiceEngine-, COM-Lifecycle-, Attachment-Collection- und WinForms-Starttests, teils für beide Architekturen; die Zusatzskripte prüfen Job-Übergabe und echtes WebView2 ohne Outlook. Selbst grüne Windows-Tests ersetzen nicht den Mail- und Installationsablauf in Outlook.

## Deutsche Formate und Lizenzen

- **#3 XRechnung UBL/CII:** am XML-Root **und** Namespace unterscheiden, nicht nur an Dateiname oder Präfix. [KoSIT-Visualisierung](https://github.com/itplr-kosit/xrechnung-visualization) (Apache-2.0) und [KoSIT-Testfälle](https://github.com/itplr-kosit/xrechnung-testsuite) als Referenz. KoSIT nutzt Saxon für die XSLT-Pipeline; der vorhandene [`XslCompiledTransform`](https://learn.microsoft.com/dotnet/api/system.xml.xsl.xslcompiledtransform) unterstützt nur XSLT 1.0. Kein Drop-in. In #3 klein entscheiden: gepinnter lokal verteilter kompatibler Prozessor nur nach Lizenz-/Runtime-Nachweis, sonst gezielte lokale Anzeige gegen KoSIT-Testfälle mit bestehender Vorschau. Kein kommerzielles Aktivierungserfordernis. Visualisierung nicht als erfolgreiche fachliche Validierung ausgeben.
- **#4 ZUGFeRD/Factur-X:** PDF-Erkennung in der Brücke ergänzen; PDF-Auswertung nur im Viewer-Prozess. XML über PDF-Anlagen/Dateispezifikationen extrahieren, auf Rechnungsformat prüfen und denselben CII-Renderer nutzen. Dateiname allein reicht nicht; gewöhnliche PDFs nicht automatisch als E-Rechnung melden. [PdfPig](https://github.com/UglyToad/PdfPig) (Apache-2.0, [.NET-Standard-2.0-Paket und EmbeddedFiles-API](https://www.nuget.org/packages/PdfPig/0.1.16)) als erster Kandidat, kein eigener PDF-Parser. Noch **kein** Nachweis für `/AF`-Varianten, Mehrdeutigkeit oder x86/x64-Auslieferung im aktuellen csc-Build; in #4 mit synthetischen PDFs und klaren Abbruchgrenzen belegen.
- **Lizenzinventar:** Originalcode und Original-Icons ISC; Copyright und Lizenztext bei Weitergabe erhalten ([LICENSE](../LICENSE)). AssoSoftware-XSL gesonderte Bedingungen, kein ISC: unveränderte Datei, Herkunft, Attribution und Lizenznachweis; deutsche Vorlagen nicht daraus ableiten. Das aktuelle Skript erzwingt und bündelt das italienische Material, also in #14 Viewer-Paketinhalt/Notices explizit überprüfen und bei nicht benötigtem FatturaPA-Pfad das Material nicht still mitliefern. WebView2-SDK-DLLs unter separaten Microsoft-Bedingungen mit `WEBVIEW2-LICENSE.txt`; Runtime separat. Office und Windows sind Zielvoraussetzungen, keine mitgelieferten Open-Source-Komponenten. Neue Komponenten erst nach Prüfung der konkreten Version und transitiven Abhängigkeiten übernehmen. [Outlook-Lizenzhinweise](../outlook/classic/THIRD_PARTY_NOTICES.md).

## Tatsächliche Prüfungen dieser Session

| Prüfung | Ergebnis |
|---|---|
| Basis-Stand, unveränderte Outlook-Quellen zum Upstream-Tag | **PASS.** `git diff --quiet d3bccf4 HEAD -- outlook/classic`: Exit 0. |
| `npm test` (Linux x86_64, Node 24.22.3) | **PASS: 18/18**, keine Fehler/Skips. Root-/Thunderbird- und gemeinsame JS-Tests, keine Outlook- oder COM-Tests. Der ältere Dokumentationstext nennt noch 16 Tests. |
| `npm run build` (Python 3.12.16), `sha256sum -c` | **PASS**, erzeugte `e-invoiceviewer-1.2.2.xpi` und prüfte dessen SHA-256. Nicht der Windows-Build. Dieser vorhandene Pfad wurde unverändert ausgeführt, nicht weiterentwickelt. |
| Outlook-Build-/Testskripte | **PASS, nur Syntaxprüfung**: Python konnte alle drei Skripte kompilieren, ohne sie auszuführen. |
| Veröffentlichtes Upstream-ZIP 0.1.7 | **PASS als Artefaktprüfung**, Download vom oben genannten offiziellen Release. SHA-256 stimmt mit GitHub-Asset-Digest überein (`6def3950829d44ec9abacf1131d50f7fc68603e00343ea88bd3147923c49010d`), ZIP-Integritätsprüfung ohne Fehler, 31 Einträge einschließlich beider EXEs, Add-in-DLL und WebView2-Loader für x86 und x64. Keine EXE ausgeführt. |
| Frischer nativer Windows-Build, Outlook-COM/WinForms, Handoff, WebView2 und Outlook-Classic-E2E | **NICHT GEPRÜFT.** Verfügbar war Linux; kein verbundener Windows-Rechner mit `csc.exe`, WebView2 und Outlook Classic. Die [bestehende CI](../.github/workflows/checks.yml) baut nur das XPI auf Ubuntu. Kein negativer Produktbefund, aber offener Nachweis und Freigabeblocker vor #14; vor #2 eine echte Windows-/Outlook-Classic-Referenzprobe vorsehen. |

**Nächster Schritt nach Review/Merge dieses Dokuments:** #2 auf geeignetem Test-Windows mit Outlook Classic beginnen. Vor dem Umbau vorhandenes ZIP/Registry-Verhalten mit synthetischen Anhängen als Ausgangspunkt erfassen. Keine Produktionsreife, kein Merge und kein Release aus dieser Bestandsaufnahme.
