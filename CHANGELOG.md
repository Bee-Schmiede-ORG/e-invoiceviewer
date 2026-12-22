# Änderungen an Belegvisier

## Belegvisier 1.6.0 · 22.12.2026 (veröffentlicht)

Nach Betreiberfreigabe als vollständige Open-Source-Workflow-Suite veröffentlicht (`viewer-v1.6.0`, 100 % Open Source, keine kommerziellen DLLs, keine neuen NuGet-Abhängigkeiten, keine Telemetrie):

- **EN-16931-Anzeige & Validierungsdiagnostik:** Erweiterte Rechnungsdarstellung (`GermanInvoice.cs`), offizielle deutsche Codelisten (`InvoiceCodeLists.cs`), **178 deutsche Regelerklärungen** (`ValidationFinding.cs`) sowie ZUGFeRD-1.0-Strukturdiagnose (`HybridStructure.cs`).
- **WebView2-HTML→PDF- & Bündel-Export:** Lokale HTML→PDF-Ausgabe für Prüfbericht, Rechnungsvisualisierung und Mail-PDF (`HtmlPdfExporter.cs`) sowie Bündel-Export (`ValidationReportExport.cs`, `ValidationReportPrint.cs`, überarbeiteter `ValidationReportDialog.cs`).
- **Einstellungen, Einrichtung & Musterdaten:** BEE-SCHMIEDE-Settings-Hub (`SettingsHubForm.cs`), 5-Schritt-Einrichtungsassistent (`SetupWizardForm.cs`), **29 gehärtete Platzhalter** inkl. Unterordner-Schemas und Editor (`InvoicePlaceholders.cs`, `PlaceholderEditorControl.cs`), begrenztes Verarbeitungsprotokoll mit bis zu **500 Einträgen** (`ProcessingLog.cs`) sowie zwei synthetische Beispielrechnungen (`SampleInvoices.cs`).
- **Outlook-Classic-Integration & Workflow:** Natives COM-`_FormRegionStartup` mit passiver Lesebereichsleiste (`OutlookFormRegion.cs`, ohne automatische Verarbeitung beim Öffnen/Auswählen), 3-Wege-Mailaktionen (`OutlookMailActions.cs`, Weiterleitung standardmäßig zur Anzeige statt stillem Versand), manuelle Stapelverarbeitung und opt-in `InboxWatcher` (**standardmäßig deaktiviert**, `AutomaticMonitoring = false`).
- **Lokale Prüfnachweise & Artefakte (`22.12.2026`):**
  - `viewer-1.6.0-setup.exe` (66.402.966 Bytes, NSIS 3.13): SHA-256 `773e2af3721028cf6be066d7490c26faa75ed7f3737280c843a5143ccd031425`
  - `viewer-1.6.0-windows.zip` (76.150.084 Bytes): SHA-256 `220a9860c53d40afdcc83fabde31e7a9fac595b78844191a7042a9b958885aa9`
  - `PortableTests.csproj` (`.NET 8.0.428` + echtes `PdfPig`), `build.py` (x86/x64, `0 Warnungen, 0 Fehler`, 19/19 native Tests, 6× Produktmetadaten `Belegvisier / BEE-SCHMIEDE / 1.6.0.0`), `test_handoff.py` (14/14), `test_hybrid_xml_sidecar.py` (12/12, 30 Laufzeitregeln bytegleich, alle 5 FeRD-Profile) und `tools/test_validation_maintenance.py` (7/7): bestanden.
  - Microsoft Defender (`1.1.26110.10`, Signaturen `1.467.118.0`, Echtzeitschutz aktiv): `installer`, `setup-extracted` (342 Dateien) und `native-payload` ohne Befund.
- **Weiterhin offen (getrennt ausgewiesen):**
  - Praktische Outlook-Classic-Abnahme [W1–W7](docs/VIEWER-150-ABNAHME.md) (inkl. neuer Lesebereichsleiste, Assistent, Einstellungs-Zentrale und Stapelverarbeitung), Authenticode-Signatur, vollständiger DPMA-/EUIPO-Markenabgleich sowie **ZUGFeRD 2.6** (ab 04.01.2027, manueller FeRD-Download).

## Belegvisier 1.5.2 (Draft-Kandidat, unveröffentlicht)

- **Ablage & Export (#64):** „Rechnung & Prüfbericht speichern“ sowie TXT-, CSV- und PDF-Berichtsexporte übernehmen den konfigurierten Standard-Ablageordner, das gewählte Namensschema und die sichere Kollisionsnummerierung `(2)` ohne stilles Überschreiben. Erweiterte Prüfung reservierter Windows-Gerätenamen und UTF-16-Surrogat-Schutz.
- **Validierung & Sicherheit:** ZUGFeRD-/Factur-X-Hybrid-PDFs im Profil `XRECHNUNG` werden vorab auf CII + XRechnung-3.0-Guideline-URN sowie auf das gematchte KoSIT-XRechnung-CII-Szenario geprüft; `xml:base` und `XInclude` werden abgelehnt; `ValidationOverview` ordnet `BR-DE-*` korrekt den `XRechnung-Zusatzregeln` zu. Der FeRD-XML-Worker liefert `svrl:text`/`@location` für die ersten 300 Befunde innerhalb eines 900-KiB-UTF-8-Budgets (`HelperSha` wird beim Build geprüft). Mehr deutsche Regelerklärungen und thread-sicherer `LastReport`-Cache („Prüfbericht“ ohne erneuten Java-Lauf, wird bei Fehler/Neulauf zurückgesetzt).
- **Rechnungsanzeige & Anlagen:** Erweiterte EN-16931-Felder (USt-IdNr./Steuernummer, Käuferreferenz/Leitweg-ID, Bestell-/Vertrags-/Projekt-/Lieferscheinreferenzen, Leistungsdatum/-zeitraum, Dokumenttyp, Mengeneinheiten, Positionsbeschreibungen, Zu-/Abschläge, Vorauszahlungen, Rundung, Steuerbefreiungsgrund, Zahlungsart-Klartext, Kontoinhaber/BIC/Mandat BT-89 korrigiert/Gläubiger-ID, gehärtete `#SKONTO#`-Rechenhilfe inkl. `#BASISBETRAG=`, „Zahlungsdaten kopieren“), fehlertolerante eingebettete Anlagen für UBL/CII (`BG-24`/`BT-125`) sowie verbesserte konservative PDF/XML-Zuordnung (inkl. Währungs- und Mehrwort-Lieferantenprüfung).
- **UI/UX (#66/#67/#43):** Aufgeräumte Toolbar mit „Mehr ▾“-Menü, separate untere Statusleiste, PDF-Vergleich mit Zoom (`Einpassen`, `75 %`–`200 %`) und Scrollbars, Standalone-„Datei öffnen …“ und abgesichertes Drag & Drop (kein UNC-Hover-Zugriff, Reparse-Prüfung, begrenztes Lesen, kein automatisches Prüfen) sowie dynamisches `getEnabled` (`GetNoteEnabled`, Fast-Exit bei leerem Cache) für die Menüband-Vermerkbuttons.
- **Wartung:** CI-Metadatenprüfung auf `Belegvisier` angepasst, Mustang 2.27.0 (`#73`) als nicht erforderlich für die Laufzeit bewertet, Dokumentation aktualisiert.
- **Prüfstand & Grenzen:** Unabhängiges Sicherheitsreview behoben und nachgetestet; lokale Build-/Testsuite und Defender-Scan ohne Befund ([Nachweise](docs/VIEWER-150-ABNAHME.md#belegvisier-152-unveröffentlichter-draft-kandidat)). Weiterhin offen: ZUGFeRD 2.6 / Factur-X 1.10 (manueller FeRD-Download), praktische Outlook-Classic-Abnahme W1–W7, Authenticode-Signatur und vollständiger Markenabgleich.

## Belegvisier 1.5.1 · 13.12.2026 (veröffentlicht)

- Neuer Produktname in Outlook, Viewer, Einrichtung und Prüfberichten. Eigenes Icon im BEE-SCHMIEDE-Stil.
- Unveränderte Installationsidentität, Speicherpfade, Einstellungen und Update-Vertrag. Originalrechnungen und neutrale Exporte unverändert.
- Bereinigtes ZUGFeRD-2.5.2-Laufzeitpaket (#71) mit den 30 benötigten Regeldateien und Lizenzhinweisen.

Sicheres Aufräumen eigener Update-Dateien, verlässliche Fehleranzeige bei Setup und Schutz fremder Verzeichnisse. Keine neuen Funktionen. [Paketnachweis](docs/FERD-71-PAKETLIZENZ.md) und [Abnahmehinweise](docs/VIEWER-150-ABNAHME.md#belegvisier-151-früherer-entwurf).

## 1.5.0 · 13.12.2026 (veröffentlicht)

Modernisierte Vorschau, Anhangsliste mit Einzelstatus und lokale, bytegleiche Originalablage. Lokale Prüfnachweise vorhanden; die [echte Outlook-Abnahme](docs/VIEWER-150-ABNAHME.md) steht aus. Der [veröffentlichte Installer](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.0) bleibt unverändert.

---
# Novità

## 1.2.2 — 11 novembre 2026

- Corretta l’apertura delle fatture XML con istruzioni di elaborazione prima dell’elemento principale, come la dichiarazione del foglio di stile.

## 1.2.1 — revisione Thunderbird

- Interfaccia localizzata in italiano e inglese, con inglese predefinito.
- Il listener dei messaggi risponde soltanto alle richieste del visualizzatore.
- Rimosso il permesso `tabs`: apertura e gestione delle schede usano le operazioni di base.
- Rimosso `licenses/` dal pacchetto Thunderbird; attribuzione e link ufficiale AssoSoftware sono nelle preferenze.

## 1.2.0 — 16 ottobre 2026

- Apertura di fatture elettroniche italiane XML e P7M, anche da postacert.eml.
- Selezione tra più fatture nello stesso messaggio.
- Accesso ai PDF incorporati su richiesta; download degli altri allegati.
- Stampa della sola fattura selezionata con conservazione degli stili e dei riempimenti.
- Opzione per consentire fatture da qualsiasi mittente; filtro SdI attivo per impostazione predefinita.
- Isolamento dei visualizzatori e limiti sui contenuti.
- Icone, attribuzione e condizioni del foglio AssoSoftware, informativa sulla riservatezza.
- Collegamento al sito dell’autore per scoprire gli altri programmi.

La firma digitale e la certificazione PEC non vengono verificate; l’estensione non è un antivirus.

L’identificatore interno resta quello delle versioni di prova, per mantenere la continuità delle installazioni.
