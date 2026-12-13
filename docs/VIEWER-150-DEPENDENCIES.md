# Viewer 1.5.0: Abhängigkeiten und KoSIT-Visualisierung

Stand: 13.12.2026 · Basis: `78ff998` / Viewer 1.4.0 · **kein Freigabenachweis für Outlook oder Installer**

## Tatsächlich gebundene Komponenten

| Komponente | Bestand → Kandidat | Entscheidung |
| --- | --- | --- |
| [Temurin 21, Windows x64](https://github.com/adoptium/temurin21-binaries/releases/tag/jdk-21.0.13.1%2B2) | `21.0.13.1+2` → unverändert | Aktuelle stabile Temurin-21-Linie. Das vorhandene JDK-ZIP ist per offiziellem Release-Digest `bbebea1469996b276683c9299c227b294f85c847039c82633218186a4ad4fbf2` gepinnt; daraus baut das Setup eine private Laufzeit. Laut [Adoptium](https://adoptium.net/news/2026/11/temurin-november-2026-cspu-java4shell) enthält diese Version den Fix für CVE-2026-114938. |
| [KoSIT-Validator](https://github.com/itplr-kosit/validator/releases/tag/v1.6.3) | `1.6.3` → unverändert | Aktuell stabil. Der in der PoC-Prüfung verwendete Standalone-JAR entspricht dem Produktionspin `799e64befca97d4080e03608c80b85dd5a5ecc5f4ae4f35d1116ec2855b9a7c9`. Der Patch gegen [GHSA-hg2c-p2m3-q29m](https://github.com/itplr-kosit/validator/security/advisories/GHSA-hg2c-p2m3-q29m) ist enthalten. Saxon-HE `12.9` ist Teil des JARs, keine neue Runtime. |
| [XRechnung-Regelkonfiguration](https://github.com/itplr-kosit/validator-configuration-xrechnung/releases/tag/v2026-08-31) / [CEN-Regeln](https://github.com/ConnectingEurope/eInvoicing-EN16931/releases/tag/validation-1.3.17) | `3.0.2`, `2026-08-31`, enthaltenes CEN `1.3.16` → unverändert | KoSIT-Konfiguration ist aktuell stabil und als Einheit geprüft: ZIP-Pin `2530cd107c414511c5d0462ec10f886910395abfca820db82e83d70bf01221a8`. CEN `1.3.17` separat verfügbar, aber kein Austausch innerhalb des offiziellen KoSIT-Regelpakets ohne normativen Vergleich. |
| [FeRD ZUGFeRD 2.6](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-26-deutsch) | Verifizierte Hybridregelbasis `2.5.2` / Factur-X `1.09.2` → unverändert | Neu verfügbar: `2.6` / Factur-X `1.10` (laut FeRD gültig ab 04.01.2027). Für Freigabe müssen der neue Regelbestand (inkl. EXTENDED/Bruttorechnung), seine Lizenz, gepinnte Prüfsummen, Profilzuordnung und fachliche Regressionen nachgewiesen sein. Keine heimliche Umstellung oder Aussage über normative Gültigkeit nach 2.6. Der gepinnte ZIP-Bestand `4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e` bleibt erhalten. |
| [veraPDF Greenfield](https://github.com/veraPDF/veraPDF-library/releases/tag/v1.30.4) | `1.30.4` → unverändert | Aktuelle stabile Linie. JAR-Pin `61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac`. Diese Version korrigiert [GHSA-5gvp-6g43-g47v](https://github.com/veraPDF/veraPDF-library/security/advisories/GHSA-5gvp-6g43-g47v) und [GHSA-73f4-hgcx-xc59](https://github.com/veraPDF/veraPDF-library/security/advisories/GHSA-73f4-hgcx-xc59); der Viewer aktiviert keine benutzerdefinierten veraPDF-Policies. |
| [PdfPig](https://github.com/UglyToad/PdfPig/releases/tag/v0.1.16) | `0.1.16` → unverändert | Aktuell stabil; NuGet `contentHash` und aufgelöste Pakete in `outlook/classic/packages.lock.json`. PDF-Parser bleibt außerhalb von Outlook im begrenzten Prozess. |
| [Microsoft WebView2 SDK](https://www.nuget.org/packages/Microsoft.Web.WebView2/1.0.4370.26) | `1.0.4258.31` → `1.0.4370.26` | Derselbe NuGet-Pakettyp, dieselben net462-Assembly- und x86/x64-Loader-Pfade; Download-SHA-256 `1c0dacac84b70109b3fd42f90c53a0ba942abc3a87590d7a4e0ccd86e4a06cf4`. `dotnet nuget verify --all` erfolgreich (Microsoft-Autor- und NuGet.org-Signatur). Windows-Agent nutzt separat installierte Evergreen-Runtime `158.0.4370.61`; [Microsofts Runtime-Sicherheitsupdates](https://learn.microsoft.com/deployedge/microsoft-edge-relnotes-security) bleiben unabhängig vom SDK. Setup enthält bzw. aktualisiert diese Systemkomponente nicht; Ziel-PC separat prüfen. |

Der [OSV-Versionenabgleich](https://google.github.io/osv.dev/api/) lieferte für 30 exakte NuGet-/Maven-Abfragen keine Treffer: NuGet-Lock inkl. transitiver Abhängigkeiten und neues WebView2-SDK; Maven-Metadaten aus dem KoSIT-Standalone-JAR, Saxon und ausgewählte veraPDF-Module. Das ist eine Anhaltsprüfung, kein umfassender Binärscan und keine Garantie, dass alle Transitiven beziehungsweise Windows-Komponenten fehlerfrei sind. Die oben genannten Hersteller-Hinweise wurden separat geprüft.

## #65: PoC und Entscheidung

[Offizielle KoSIT-Visualisierung v2026-12-03 für XRechnung 3.0.2](https://github.com/itplr-kosit/xrechnung-visualization/releases/tag/v2026-12-03), ZIP-SHA-256 `6e35ec10b45a72c36bb4ff120aa0d7722681f8b3b3dfff6069a5014d498d0be1` (Download gegen offiziellen Digest geprüft). Upstream-Projekt Apache-2.0; HTML bindet FileSaver.js (MIT) ein; PDF-Zweig bringt zusätzliche FOP-/Font-Anforderungen mit (mitgelieferte Source-Serif-Pro-Schrift: SIL OFL). Keines dieser Artefakte wird in den Kandidaten übernommen.

Lokaler PoC: XML → KoSIT-Zwischenmodell → HTML mit dem gepinnten KoSIT-JAR/Saxon und offizieller Temurin-`21.0.13.1+2`-JRE. Nur gepinnte, ausdrücklich freigegebene lokale Ressourcen, DTD/XInclude und externe Funktionen gesperrt, kein Öffnen des generierten HTML im Browser. Die Rechnungen sind KoSIT-Testdokumente oder generierte Testdaten; keine echten Rechnungen, externen Dienste oder Geschäftsvorgänge.

| Probe | Kaltlauf auf Windows (ein Lauf) | HTML-Größe | Beobachtung |
| --- | --- | --- | --- |
| KoSIT `maxRechnung_ubl.xml` | 2,6 s | 123.754 B | z. B. fachlich nützliche zusätzliche Referenzen, darunter Vertrags- und Vergabereferenz |
| KoSIT `maxRechnung_creditnote.xml` | 3,3 s | 123.087 B | eigener UBL-Gutschriftpfad |
| Projektfixture `TEST-CII` aus `GermanInvoiceSmoke.cs` | 5,5 s | 48.290 B | Ausgabe der synthetischen CII-Daten, kein formaler Validitätsnachweis |

**No-Go für produktive Integration in 1.5.0.** Die Roh-Ausgabe enthält in allen drei Proben zwei eingebettete Skripte und Inline-Handler, ohne eigene restriktive CSP; der Upstream unterstützt zusätzlich externe Verweise und einen Anhang-Download. Der Viewer soll diese Funktionen nicht freischalten. Vollständiger Vergleich über UBL/CII und alle Hybridprofile, begrenzte Sanitizer-/Worker-Integration, Offline-/Outlook-Abnahme und PDF/Druck wären gesondert nachzuweisen. Das Sicherheitsniveau für die Anzeige bleibt unverändert; `GermanInvoice` bleibt der sichere Standard. Der Installer erhält durch den PoC weder neue Laufzeit noch XSLT-Dateien. Anzeige, Regelprüfung und unverändertes Original bleiben getrennt. #65 ist mit der dokumentierten Entscheidung abgeschlossen.

## 13.12.2026: Upstream- und Weitergabeabgleich

Die stabilen Pins von Temurin 21, KoSIT, XRechnung, veraPDF, PdfPig und WebView2-SDK entsprechen den geprüften Herstellerständen. Das SDK ist nicht der Evergreen-Runtime-Stand auf dem Ziel-PC. Kein Upgrade allein wegen einer höheren Versionsnummer; das als Einheit geprüfte KoSIT-Regelpaket bleibt unverändert.

**ZUGFeRD 2.6 / Factur-X 1.10:** Der Nutzen liegt in aktueller Austauschkompatibilität, nicht in einem neuen Viewer. Der Wechsel ist ein abgegrenztes Regelpaket-Projekt: Berechtigungen und Hashes, fünf Profil-Pins (inkl. CodeDB), alte und neue Positiv-/Negativfälle, PDF/A und Hybrid-Bindung, EXTENDED-Bruttorechnung und Fehlerberichte prüfen. Keine Parallel-Engine, kein Rendererwechsel und keine Aussage, dass 1.5.0/1.5.1 bereits nach 2.6 prüfen. Bis dahin 2.5.2 beibehalten.

**Weitergabe:** 1.5.1 liefert nur den [bereinigten technischen Regelbestand mit Lizenznachweis](FERD-71-PAKETLIZENZ.md). Die Prüfung des früheren 1.5.0-Vollpakets und die Folgerungen sind dort separat dokumentiert.
