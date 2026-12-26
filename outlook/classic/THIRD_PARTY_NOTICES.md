# Materiali di terzi nel prototipo Outlook classico

## AssoSoftware

Il foglio shared/assets/assofattura.xsl è di proprietà di AssoSoftware, che lo mette a disposizione gratuitamente secondo le proprie condizioni. È copiato invariato dall’originale verificato nella versione Thunderbird. Non è coperto dalla licenza ISC del codice originale.

- Pagina: https://www.assosoftware.it/servizi-offerti/assoinvoice/
- Archivio originale: https://www.assosoftware.it/wp-content/uploads/2025/03/FoglioStileAssoSoftware.zip
- Condizioni ufficiali incluse: licenses/AssoInvoice-LICENSE.pdf
- Provenienza verificata: licenses/assosoftware-provenance.json
- La clausola 2.2 delle condizioni prevede la distribuzione con applicazioni proprie alle condizioni indicate dal titolare.

Non è dichiarata alcuna approvazione o affiliazione ufficiale.

## Microsoft WebView2 SDK

I file Microsoft.Web.WebView2.Core.dll, Microsoft.Web.WebView2.WinForms.dll e WebView2Loader.dll provengono dal pacchetto Microsoft.Web.WebView2 su NuGet.

Versione, origine e SHA256 del pacchetto sono registrati in WEBVIEW2-ORIGIN.json. Le condizioni Microsoft sono riprodotte integralmente in WEBVIEW2-LICENSE.txt.

Il runtime WebView2 è un requisito esterno installato da Microsoft e non viene incluso nello ZIP.

## Codice originale

Codice originale e configurazione: licenza ISC, vedi LICENSE.

## PDF-Auslesung für ZUGFeRD/Factur-X

[PdfPig 0.1.16](https://www.nuget.org/packages/PdfPig/0.1.16) (Apache-2.0) liest
eingebettete Dateien. Es führt keinen PDF-Inhalt aus. Paket und transitive
Abhängigkeiten sind in `packages.lock.json` festgeschrieben. Quellen:
[PdfPig](https://github.com/UglyToad/PdfPig),
[Apache 2.0](https://www.apache.org/licenses/LICENSE-2.0),
[.NET-Bibliotheken](https://github.com/dotnet/runtime/blob/main/LICENSE.TXT).
Die zugehörigen Lizenztexte werden beim Paketbau mitgeliefert.

## Bildvorschau von PDF-Seiten unter Windows

Die lokale Rasterdarstellung verwendet die unter Windows vorhandene API
[`Windows.Data.Pdf`](https://learn.microsoft.com/de-de/uwp/api/windows.data.pdf).
Die API-Verträge aus dem offiziellen NuGet-Paket
[Microsoft.Windows.SDK.Contracts 10.0.19041.1](https://www.nuget.org/packages/Microsoft.Windows.SDK.Contracts/10.0.19041.1)
und dessen Runtime-Referenzen dienen der Kompilierung und sind in
`packages.lock.json` festgehalten. Der Windows-PDF-Renderer wird nicht gebündelt.

## Private Java-21-Laufzeit (Eclipse Temurin)

Für die optionale lokale Rechnungsprüfung wird eine per `jlink` erzeugte private
Java-21-Laufzeit (Eclipse Temurin 21.0.13.1+2) mitgeliefert, ohne `JAVA_HOME`
oder `PATH` zu verändern. Lizenz: GNU General Public License v2 mit Classpath
Exception (`licenses/Temurin-GPLv2-CE.txt`, `licenses/Temurin-NOTICE.txt`).
Quellcode: https://github.com/adoptium/jdk21u

## Validatoren & Regelwerke (Offline-Bündelung)

- **KoSIT Validator 1.6.3** (`validator-1.6.3-standalone.jar`): Apache-2.0
  (`licenses/PdfPig-Apache-2.0.txt`), enthält **Saxon-HE 12.9** unter MPL-2.0
  (`licenses/veraPDF-MPL-2.0.txt`). Quellcode:
  https://github.com/itplr-kosit/validator/releases/tag/v1.6.3 und
  https://github.com/Saxonica/Saxon-HE
- **XRechnung-Regelwerk 2026-08-31** (XRechnung 3.0.2 / CEN EN 16931):
  https://github.com/itplr-kosit/validator-configuration-xrechnung/releases/tag/v2026-08-31
- **veraPDF 1.30.4** (`cli-1.30.4.jar`): Dual-lizenziert unter GPL-3.0-or-later
  oder MPL-2.0 (`licenses/veraPDF-MPL-2.0.txt`). In diesem Paket unter MPL-2.0
  als unveränderte externe CLI verwendet. Quellcode:
  https://github.com/veraPDF/veraPDF-library/releases/tag/v1.30.4 und
  https://github.com/veraPDF/veraPDF-apps/releases/tag/v1.30.4
- **FeRD ZUGFeRD 2.5.2 / Factur-X 1.09.2** (`ZUGFeRD-2.5.2-rules.zip`):
  Technischer Auszug: 20 XSDs, 5 Schematron-XSLTs und 5 CodeDBs, jeweils bytegleich zur Quelle (https://www.ferd-net.de). Apache-2.0-Lizenztext und Herkunftshinweis liegen im ZIP; keine Spezifikationen, Muster oder Logos. Die CodeDBs sind technische Bestandteile des Schematron-Prüflaufs. Belegvisier ist eine Anwendung der EN-16931-Veröffentlichung; die Wiedergabe der technischen Inhalte erfolgt gemäß den veröffentlichten FeRD-Bedingungen mit Erlaubnis von CEN und DIN als Inhabern der Urheberrechte an der Norm. Keine Produktbilligung durch CEN, DIN, FeRD oder FNFE-MPE.

## PDF-Nachbearbeitung & PDF/A-2b (PDFsharp 6.2.4, MIT)

[PDFsharp 6.2.4](https://www.nuget.org/packages/PDFsharp/6.2.4) (MIT-Lizenz,
`licenses/PdfSharp-MIT.txt`; bewusst auf dem letzten MIT-lizenzierten 6.2.x-Stand
festgeschrieben, nicht 6.5+/AGPL) bettet Original-Mailanhänge als `/EmbeddedFiles`
in lokal erzeugte E-Mail-PDFs ein und erzeugt PDF/A-2b-Prüfberichte. Transitive
Abhängigkeiten (`Microsoft.Extensions.Logging.Abstractions`,
`System.Security.Cryptography.Pkcs`, MIT-Lizenz, `licenses/Dotnet-MIT.txt`) sind
in `packages.lock.json` festgeschrieben. Quellcode:
https://github.com/empira/PDFsharp

