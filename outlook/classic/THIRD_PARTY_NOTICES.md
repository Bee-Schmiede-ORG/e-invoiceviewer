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
