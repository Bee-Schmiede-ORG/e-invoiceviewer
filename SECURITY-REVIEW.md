# Sicherheitsreview – BEE-SCHMIEDE E-Rechnung (Outlook-Viewer)

## Draft-Kandidat 1.5.2 – unveröffentlicht (20.12.2026)

Unveröffentlichter Entwurf (`viewer-v1.5.2`, **kein** öffentliches Update; veröffentlicht bleibt `viewer-v1.5.1`). Im unabhängigen adversariellen Code- und Sicherheitsreview des Erststands (`d7a89cb`) wurden **1 High-Befund**, **8 Medium-Befunde** und mehrere Low-Befunde festgestellt. Alle relevanten Befunde wurden vor dem abschließenden Paketlauf behoben und durch Regressionstests abgesichert:

- **HIGH behoben:** Hybrid-`XRECHNUNG` prüft jetzt vor `InvoiceValidation.Run` lokal (inkl. eigenem `XmlException`-Catch) auf CII + exakte XRechnung-3.0-Guideline-URN sowie anschließend auf das gematchte KoSIT-XRechnung-CII-Szenario (`ContainerStatus` und `verapdf-report.xml` bleiben erhalten). `InvoiceValidation.Run` lehnt nun auch `xml:base` und `XInclude` ab.
- **MEDIUM behoben:** `HybridXmlCheck.java` begrenzt `location`/`message` auf die ersten 300 Findings innerhalb eines 900-KiB-UTF-8-Budgets (kein Downgrade stark fehlerhafter Rechnungen auf `Technical`; `build.py` prüft `HelperSha` jetzt automatisch); `ValidationOverview` ordnet `BR-DE-*`-Fehler in Hybrid-`XRECHNUNG` korrekt den `XRechnung-Zusatzregeln` zu; Skonto-Rechnungshilfe behandelt `#BASISBETRAG=`, negative Beträge, `Decimal`-Überlauf und Datums-Überlauf sicher; CII-BT-89-Pfad (`SpecifiedTradePaymentTerms/DirectDebitMandateID`) korrigiert; `SuggestSeparateXml` vermeidet Sperren durch Einzellabels, prüft Mehrwort-Lieferanten und Währung; BG-24-Anlagenfehler isoliert; Drag & Drop / `LoadLocalFiles` ohne UNC-Hover-Zugriff, mit Reparse-/UNC-Prüfung, begrenztem `FileStream` und Batch-Fehlerisolation; `LastReport` wird bei Fehler/Neustart zurückgesetzt und XML im Worker-Thread statt über UI-`XmlDocument` geparst.
- **LOW / Defense-in-Depth behoben:** Doppel-Rendering in `LoadReplacementFiles` vermieden, `GetNoteEnabled` mit `knownChecks.Count == 0`-Fast-Exit, `ValidationReportExport` erweitert reservierte Windows-Gerätenamen und Surrogat-Schutz.
- **Exakte Artefakte & Defender:** `viewer-1.5.2-setup.exe` SHA-256 `254cb52a0ded0750bafff5f6d19270c88ddf0e3d6d6221bc00c8736b0b36e8aa` (65.719.359 Bytes), `viewer-1.5.2-windows.zip` SHA-256 `b1577aaa362cc43a117a9977b73e6e677e40125b555764507aae114ab7ebb361`. Microsoft Defender (`1.1.26110.10`, Signaturen `1.467.87.0`, Echtzeitschutz aktiv): `installer`, `setup-extracted` und `native-payload` ohne Befund (`Exitcode 0`).
- **Offene Restrisiken:** Unsignierter Installer (keine Authenticode-Signatur), offene praktische Outlook-Classic-Abnahme W1–W7 (inkl. Process-Monitor-Netzwerkspur und `ShowDialog`), ZUGFeRD 2.6 steht als separates Regelpaket-Update nach manuellem FeRD-Download aus.

## Abnahmekandidat 1.5.0 – noch nicht veröffentlicht

Die Korrekturen betreffen ausschließlich den Windows-/Outlook-Viewer: kanonischer Downloadpfad und kontrollierte HTTPS-Weiterleitungen, Windows-Prozessgrenzen beim KoSIT-Aufruf mit Exitcode-/Berichtsabgleich, geprüfte lokale Übergabeordner, konfliktfeste Anhangsauswahl, kein Löschen fremder Dateien beim Berichtsexport, serialisierte Registrierung und getrennte Validatorbestände für den Rückfall. Das Setup setzt keine PowerShell-Ausführungsrichtlinie. Die bisherigen Sicherheitsnachweise bleiben historische Nachweise; sie ersetzen weder den Defender-Scan des Kandidaten noch die echte Outlook-Netzwerkabnahme. [Praktische Abnahme 1.5.0](docs/VIEWER-150-ABNAHME.md)

## Veröffentlichter Konsolidierungsstand: Version 1.4.0 (`viewer-v1.4.0`, 10.12.2026)

Die nachfolgenden Abschnitte ab *1.1.0* bis *1.2.0* dokumentieren unverändert den historischen Auditverlauf. Für das veröffentlichte Release **[`viewer-v1.4.0`](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.4.0)** (Commit `c69213c8a473cc1df04aa12565116bc2ce27b201`, [Windows-CI 48601245404](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48601245404): `outlook-package`, `single-setup` und `candidate-defender` grün) gelten gegenüber 1.2.0 folgende konsolidierte Sicherheits- und Architekturänderungen:

- **Vollständige Offline-Bündelung (ab 1.3.0):** Private, per `jlink` erzeugte Java-21-Laufzeit (Eclipse Temurin) ohne Abhängigkeit von oder Änderung an `JAVA_HOME`/`PATH`. KoSIT 1.6.3, XRechnung `2026-08-31`, veraPDF 1.30.4 (`cli-1.30.4.jar`) und FeRD `ZUGFeRD_2.5.2_DE.zip` werden fest gebündelt und per SHA-256 verifiziert; der Viewer lädt zur Laufzeit keine Validatoren oder Regelwerke herunter (`EnsureDependencies.ps1` führt keine Downloads mehr aus). **Mustang 2.26.0 (SR-02) bleibt dauerhaft deaktiviert.**
- **Keine automatischen Hintergrund-Updateabfragen (ab 1.3.0):** Die optionale Hintergrund-Updateprüfung wurde entfernt. **„Nach Updates suchen“** kontaktiert ausschließlich auf ausdrücklichen Klick die GitHub-Release-API für `Bee-Schmiede-ORG/e-invoiceviewer` (ohne Belegdaten) und verifiziert heruntergeladene Setup-Pakete per SHA-256.
- **Prüfbericht & Exporte (1.4.0):** Standard-PDF-, CSV- (mit Formelschutz), TXT-, Validator-XML-Export sowie gemeinsames Speichern von Original und Bericht laufen ausschließlich auf ausdrückliche Nutzeraktion, mit Dateinamenbereinigung, SHA-256-Bindung an die Originalbytes und ohne stilles Überschreiben.
- **Veröffentlichtes 1.4.0-Setup:** `viewer-1.4.0-setup.exe`, SHA-256 `98af8046193d15b27abcc5e1d1439f377dbdeb4cce70abb788c2feace483e33b`, CI-Defender-Job (`candidate-defender`) ohne Fund.
- **Offene Restpunkte & ehrliche Grenzen:**
  1. **Keine Authenticode-Signatur:** Der Installer bleibt unsigniert; Windows SmartScreen kann vor unbekanntem Herausgeber warnen.
  2. **Microsoft Edge WebView2 Runtime:** Im 1.2.0-NetLog-Audit war die einzige externe Verbindung `config.edge.skype.com` in der leeren Startphase (`0` Bytes in den Rechnungsphasen). Eine absolute Netzwerkfreiheits-Garantie für alle künftigen Microsoft-Runtime-Versionen ergibt sich daraus nicht.
  3. **Praktische Ziel-PC-Abnahme von 1.4.0:** Die protokollierte praktische Abnahme von `viewer-1.4.0-setup.exe` in echtem Microsoft Outlook Classic (synthetische XRechnung + ZUGFeRD, Offline-Validierung, Exporte, Rückfall) ist in [docs/VIEWER-RELEASE-ABNAHME.md](docs/VIEWER-RELEASE-ABNAHME.md) noch offen.

---

## Historisches Sicherheitsreview – Stand 1.1.0

**Historischer Stand 1.1.0, 10.12.2026 · Entscheidung damals: keine Freigabe für echte Rechnungen oder Veröffentlichung.** Im geprüften Viewer-Quellcode wurde kein absichtlicher Upload, keine Backdoor und keine eigene versteckte Telemetrie gefunden. Das ist keine Garantie für alle Laufzeiten oder Binärdateien. Ein WebView2-Kindprozess hatte beim Öffnen einer synthetischen Datei ohne Updateaktion tatsächlich eine externe Verbindung. Übertragener Inhalt und Zweck sind nicht belegt. Zudem sind mehrere bekannte Schwachstellen in einer optionalen Java-Komponente offen. Keine Produktänderung und keine Schutzfunktion deaktiviert.

## 1.2.0: WebView2-Verbindung erklärt; allgemeine Abnahme getrennt

Getestet wurde der unveränderte x64-Viewer aus
[Build 48568658035](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48568658035),
nativer ZIP-SHA-256 `61642f4cf84011b33c3eb964a1e653ebb9cfcd15d3e3fae9bf172f2e453c5b9d`,
`OutlookPreview.exe` SHA-256 `0d2d24ec48b2b3c11d1add8a5480c4497a7fda2f02826f4655eae4ff4b80c7e0`.
Der [Auditlauf](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48570992048/job/149238654733) verwendete WebView2 158.0.4370.45, je eine leere
Ansicht und zwei Läufe mit sichtbarem synthetischem Marker. Keine Updateaktion,
kein Java, kein Outlook, keine echten Daten.

- **SR-01 (konkret beobachtete Verbindung): eingeordnet.** Beim Start ohne
  Rechnung erlaubte Windows für `msedgewebview2.exe` TCP/443 zu
  `150.171.22.17`. NetLog zeigt in dieser Phase GET-Anfragen an
  `https://config.edge.skype.com/config/v1/Edge/158.0.4370.45`. Das ist
  [Microsofts Edge-Konfigurationsdienst](https://learn.microsoft.com/en-us/deployedge/microsoft-edge-security-endpoints#experimentation-and-configuration-service).
  Der Aufruf trat ohne Rechnung auf; es war weder ein Rechnungs-Upload noch
  eine Viewer-Updatesuche. UDP/53 ging an den [Azure-DNS-Dienst](https://learn.microsoft.com/en-us/azure/virtual-network/what-is-ip-address-168-63-129-16).
- In beiden Rechnungsphasen war der Marker sichtbar. NetLog verzeichnete in
  beiden Phasen null `URL_REQUEST_START_JOB` und null
  `SSL_SOCKET_BYTES_SENT`. Die Auswertung fand keinen extern übertragenen
  Marker und keinen protokollierten externen Windows-Netzzugriff der
  beobachteten Viewerprozesse in diesen Phasen. Das ist kein allgemeines
  Versprechen, dass jede WebView2-Version ohne Netzwerk arbeitet.
- Netzprotokollierung war auf den separaten Testlauf beschränkt. Microsofts
  [NetLog-Option](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/webview-features-flags)
  beobachtet den Browserprozess. App-seitige Filter
  [WebResourceRequested](https://learn.microsoft.com/en-us/microsoft-edge/webview2/how-to/webresourcerequested)
  sind keine Sperre für den Runtime-Verkehr. Kein Bedarf, SmartScreen oder
  Diagnose-/Sicherheitsfunktionen für diesen Befund abzuschalten.
- [Defender](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48571260412/job/149239601733) hat die exakte Setup-Datei, ihre entpackten Inhalte und
  das native Archiv mit **aktivem Echtzeitschutz** auf einem isolierten
  Windows-Runner ohne Fund gescannt. Installer-SHA-256:
  `b65511ccaf187833f9f508dc0f156ae0c48a56c423ac1e6157b8665274de47f9`.
  Authenticode: **nicht signiert**. Eine Windows-Herausgeberwarnung bleibt
  möglich. Kein Sicherheitsmechanismus wurde deaktiviert.

Noch offen: protokollierte praktische Prüfung des vollständigen
Outlook-/Validatorpfads und der in der
[Freigabeakte](docs/VIEWER-RELEASE-ABNAHME.md) genannten Installations-/Rückfallfälle.
Die positive Betreiberrückmeldung bleibt als solche dokumentiert; sie ist
keine Netzaufzeichnung für den Validator und keine Messung des endgültigen
Installers auf dem Ziel-PC.

## Gegenstand und nachvollziehbare Belege

- Vollständige Windows-Viewer-Linie von [Upstream `222415ef`](https://github.com/ghedy/e-invoiceviewer/commit/222415ef3329b9312093ab5ab4b3c739a897b471) bis [Kandidat `55bcbd0c`](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/commit/55bcbd0c2afe54574497f6c81430921995efdcb1). [Geprüfter PR-Kopf `ec1c758d`](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/commit/ec1c758dab5add6ec03f8db7b6ed39b4f98c8bf7) ändert gegenüber dem Paket nur die Outlook-Testcheckliste. Untersucht wurden COM, IPC, MIME-/CMS-/XML-/PDF-Verarbeitung, Legacy-XSL, deutsche Darstellung, Speichern, Vergleich, WebView2, Updates, Validatoren, Nutzer-Setup, NSIS und Build-/CI-Eingaben. Thunderbird, Android und Archiv sind nicht Teil des Windows-Installationspakets; keine Aussage über deren Laufzeit.
- [Windows-Kandidatenbuild und Tests](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100924), [unverändertes Einzelsetup-Artefakt](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100924/artifacts/16402105861), Entwicklungs-ZIP aus demselben Lauf. Die bereits veröffentlichten CI-Artefakte wurden für die Prüfung benutzt, nicht neu gebaut oder ersetzt.
- [Erstes Windows-Audit mit Dateiinventar und TCP-Stichprobe](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48539527646/job/149127678037), [zweites Windows-Audit mit synchronem Defender-Scan und TCP-Nachweis](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48539869750/job/149128868043). Der separate Audit-Workflow liegt auf einem isolierten Prüfbranch; er verändert nicht die vorhandenen Produktworkflows. Keine Installation oder COM-Registrierung in Outlook vorgenommen. Im Viewer ausschließlich die synthetische Upstream-Testrechnung verwendet. Alle anderen Format-/Fehlerprüfungen in der portablen Suite arbeiten mit synthetischen Belegen.
- Unabhängig erneut ausgeführt: 18/18 JavaScript-Regressionstests (Upstream-/XPI-Pfad, kein Outlook-Nachweis), 34/34 portable .NET-Prüfungen (XML, Hybrid-PDF, Berichte, Updateauswahl, simuliertes HTTP), frischer `--locked-mode`-Restore und NuGet-Vulnerabilitätsabfrage mit transitiven Viewer-Paketen. Der Paketlauf weist außerdem x86/x64, COM-/Start-/Handoff-Prüfungen und WebView2-Vorschau ohne Outlook nach.

## Tatsächliche Windows-Testergebnisse

| Prüfung | Beobachtung | Reichweite |
|---|---|---|
| Microsoft Defender Custom Scan | Microsoft-signiertes `MpCmdRun`, Engine `1.1.26100.4`, Signaturen `1.463.657.0`, Modus Normal. Für Setup, natives entpacktes Windows-Paket und aus der Setup-EXE extrahierte Dateien je Exit 0; drei Start- (1000) und drei Ende-Ereignisse (1001), kein Erkennungsereignis 1116. | **Kein Fund in diesem Scan.** Echtzeitschutz im gehosteten Runner war bereits aus; nichts daran geändert. Kein Ersatz für Ziel-PC-Scan mit aktuellem Defender. |
| TCP-Lauf 1 | 24 Abtastungen, Viewer und `msedgewebview2.exe` als Nachkomme, kein externer TCP-Eintrag in der Stichprobe. | Null Stichprobentreffer sind kein Offline-Nachweis. |
| TCP-Lauf 2 | 24 Abtastungen, gleicher Viewer-Dateistand; `msedgewebview2.exe` mit `150.171.22.17:443`, Zustand `Established`. Kein Updateklick, kein Validator gestartet. | **Ausgehende TCP-Verbindung belegt.** Kein TLS-/DNS-/Payload-Mitschnitt; weder Dienst noch Übertragungsinhalt belastbar zuordenbar. |
| Vollständige Laufzeitüberwachung auf Ziel-Windows | **Nicht ausgeführt.** Nur gehosteter Windows-Runner, kein erreichbarer Test-PC mit Outlook Classic. | UDP, kurzlebige TCP-Verbindungen, Outlook-Add-in, Druck, Updateklick, Standardbrowser/PDF-Handler, Java/KoSIT/Mustang und Betriebssystemdienste nicht flächendeckend erfasst. |

[ARIN RDAP](https://rdap.arin.net/registry/ip/150.171.22.17) weist den Bereich `150.171.0.0/16` Microsoft Corporation zu. Das belegt den Netzinhaber, nicht den konkreten Dienst oder Inhalt. Microsoft dokumentiert [Diagnosedaten, Windows-Datenschutzeinstellungen und SmartScreen in WebView2](https://learn.microsoft.com/de-de/microsoft-edge/webview2/concepts/data-privacy). Eine legitime Runtime-Verbindung ist plausibel. Das ist kein Beweis, dass diese konkrete Verbindung Telemetrie war oder ausschließlich unkritische Daten enthielt. SmartScreen oder Defender nicht abschalten.

## Inventar: Laufzeitnetzwerk, Prozesse und Downloads

| Bereich | Ziel, Daten und Auslöser |
|---|---|
| Outlook und Viewer | [Addin.cs](outlook/classic/src/Addin.cs) liest nur den angeklickten Mailkontext, deklarierte Absender-/MAPI-Metadaten und Anhänge; eingebettete Nachrichten werden über Outlook lokal geöffnet. Der feste Viewerpfad erhält ein lokales JSON-Manifest und temporäre Anhangsdateien, kein Shell-Aufruf. [BridgeSupport.cs](outlook/classic/src/BridgeSupport.cs) prüft Pfade, Dateinamen, Reparse Points und Größen; [Preview.cs](outlook/classic/src/Preview.cs) versucht das Aufräumen. Outlook/Exchange selbst kann bei nicht lokal vorliegenden Anhängen Netzwerkzugriffe ausführen; das ist kein eigener Viewer-Upload und auf Ziel-Windows offen. |
| Lokale Darstellung, Druck und Export | [InvoiceEngine.cs](outlook/classic/src/InvoiceEngine.cs) sperrt DTD/Resolver und XSLT-Skripte; Legacy-XSL ist Paketbestandteil. [GermanInvoice.cs](outlook/classic/src/GermanInvoice.cs) HTML-kodiert Daten. [ViewerForm.cs](outlook/classic/src/ViewerForm.cs) nutzt generiertes `data:`-HTML, CSP sowie eingeschränkte Navigation; WebView-Skripte, Hostobjekte, Nachrichten, Downloads und Berechtigungen sind blockiert. Druck geht an den Systemdialog, der Originalexport an einen bewusst ausgewählten Dateipfad. Netzwerkdruck, UNC-/Sync-Ziele sind vom Nutzer/Host mögliche Übertragungswege, nicht Standard-Uploads des Viewers. |
| Externe PDF-Anzeige | Nach eigener Bestätigung öffnet Windows eine lokale Kopie im registrierten PDF-Programm. Dieses Programm und dessen Datenschutz-/Netzverhalten kontrolliert der Viewer nicht. Der PDF-Textvergleich benutzt dagegen PdfPig lokal, ohne PDF-Plugin im Viewer. |
| Update | [ReleaseUpdates.cs](outlook/classic/src/ReleaseUpdates.cs) nutzt per GET ausschließlich `https://api.github.com/repos/Bee-Schmiede-ORG/e-invoiceviewer/releases` mit begrenzter Paginierung; manuell oder ausdrücklich eingeschaltete Hintergrundprüfung (Standard aus). Versions-User-Agent und übliche HTTP-/IP-Metadaten, kein Rechnungs-Payload, keine App-Anmeldung, Cookies und Redirects aus. Nach Bestätigung Browser auf festem Repo-Release-Link `https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-vX.Y.Z`; kein Download oder Start eines Installers durch die App. |
| WebView2-Laufzeit | Installierte Microsoft-Runtime, eigener Profilordner/InPrivate, separate Chromium-Prozesse. Die Navigationseinschränkungen der App sind keine Firewall für Runtime-Hintergrundverbindungen. Externer TCP-Eintrag siehe oben. |
| Java/KoSIT/Mustang | Erst nach „Rechnung prüfen“: [InvoiceValidation.cs](outlook/classic/src/InvoiceValidation.cs) startet `JAVA_HOME/bin/java.exe` ohne Shell, mit lokaler JAR und temporärer Rechnungskopie; begrenzter Heap/Timeout/Bericht, sensible Java-Optionsvariablen entfernt. HTTP-Resolver sind nicht vorgesehen; lokale Schema-/Stylesheetauflösung ist zugelassen. Kein Elternprozess- oder Betriebssystem-Netzisolationsbeleg. Das Programm lädt Java, JARs und Regelpakete nicht selbst herunter. |
| Setup | [ViewerSetup.nsi](outlook/classic/installer/ViewerSetup.nsi) entpackt eingebettete Dateien und ruft die feste eigene Setup-EXE für Probe/Installation/Entfernung auf. [Setup.cs](outlook/classic/src/Setup.cs) prüft Office, .NET und WebView2 lokal, legt Dateien unter LocalAppData ab und registriert eigene HKCU-ProgID/CLSID/Outlook-Add-in. Kein eingebauter Download, keine Elevation, keine Manipulation der Office-Schutz-/Sperrliste. Upgrade und Rückfall auf echtem Rechner weiterhin offen. |
| Build und Dokumentation | Nur Build/Audit: GitHub Actions/Artefakte und Buildwerkzeuge, NuGet-Pakete und angeheftetes WebView2-SDK, .NET-/Python-Tooling, Ubuntu-APT (signierte Paketmetadaten, CI-Mirror über HTTP), Upstream- und optional manuelle Java-/Regelwerk-Downloads. XML-Namespace- und MAPI-URIs sind Bezeichner, keine Requests. Vendor-Links in Dokumentation sind nicht automatisch aufgerufene Endpunkte. |

## Herkunft, Prüfsummen, Abhängigkeiten

- SHA-256 der **EXE**: `ab06a0e5f7c020b4b50ea98ae42dff2f89258800fd032091442840923fe4d151`; natives x86/x64-ZIP: `aecf5176e22c1f8fb2d4dcbf56290128f777685901f8d597a35a1631fbb5f7e4`. Beide stimmten mit den mitgelieferten Prüfsummen überein. Das ist Identität im Build, kein unabhängiger Herausgebernachweis. Windows-Authenticode: Setup, Viewer, Add-in und Uninstaller nicht signiert.
- **64/64** Dateien der beiden Architektur-Ordner sind zwischen extrahierter Einzel-EXE und nativem ZIP bytegleich. Der zusätzliche OutlookProbe ist die identische x86-Setup-EXE. NSIS `nsDialogs.dll`, `System.dll` und das Wizard-Bitmap stimmen bytegleich mit dem unabhängig von Ubuntu bezogenen `nsis-common 3.09-4ubuntu1` überein. Der erzeugte Uninstaller-Stub ist inventarisiert, aber nicht separat bitreproduziert. Hash jedes extrahierten Pfads und Signaturstatus stehen im [Windows-Inventar](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48539869750/job/149128868043).
- **36/36** nach Namen und Architektur abgeglichene Fremd-Dateikopien: beide Microsoft-WebView2-Managed-DLLs, der passende Native Loader, Microsoft-Lizenz, sieben PdfPig-DLLs 0.1.16, die durch den Lock aufgelösten fünf Microsoft/.NET-Runtime-DLLs und Legacy-XSL sowie Lizenz-PDF. Microsoft-DLLs stimmen mit den unabhängig bezogenen Paketen überein; eingebettete Microsoft-DLLs meldeten Authenticode `Valid`. PdfPig-DLLs sind nicht Authenticode-signiert, stimmen aber mit dem offiziellen NuGet-Paket überein. Der [WebView2-SDK-Lock](outlook/classic/webview2-lock.json) (1.0.4258.31) und der [NuGet-Lock](outlook/classic/packages.lock.json) wurden erneut überprüft. AssoSoftware-XSL/PDF stimmen mit dem Repo-Provenienzlock überein; Hersteller-ZIP lieferte HTTP 403, daher kein frischer direkter Herstellerabgleich. Microsoft Edge WebView2 **Runtime**, Office, Windows und Java selbst sind Hostabhängigkeiten und nicht als Binärdateien im Setup enthalten.
- NuGet-Audit des gelockten Viewer-Projekts inkl. transitiver Pakete meldete bei der abgefragten Quelle keinen bekannten Befund. Das umfasst nicht die installierte WebView2-Runtime, .NET/Windows/Office, den Java-Host oder alle in Java-Fat-JARs geschatteten Klassen. Vor Abnahme tatsächliche Hostversionen und Patchstände prüfen.
- Offizielle KoSIT-1.6.3- und Mustang-2.26.0-JARs sowie KoSIT-Regel-ZIP 2026-08-31 stimmten mit den Upstream-Digests überein; `scenarios.xml` zusätzlich mit dem Code-Pin. SaxonJ-HE-Version laut den geprüften JARs: 12.9 (KoSIT), 12.10 (Mustang). OSV-Abgleich: **94 identifizierte Maven-Paket-/Versionspaare**; innerhalb dieses Inventars keine Meldung für KoSIT, aber gemeldete verwundbare Bibliotheken im optionalen Mustang-JAR. Das ist kein vollständiger SBOM-/Reachability-Nachweis.

## Befunde und Freigabeauflagen

| ID | Bewertung | Befund · kleinste sinnvolle Maßnahme |
|---|---|---|
| SR-01 | **Hoch · Freigabeblocker** | **Unaufgeklärte WebView2-Verbindung im Offline-Anzeigeszenario.** TCP/443 aus dem WebView2-Kindprozess ist nachgewiesen; keine DNS-/TLS-/Inhaltszuordnung und kein Hinweis auf einen konkret nachgewiesenen Rechnungsabfluss. Auf isoliertem Ziel-Windows DNS, TCP/UDP und den Prozessbaum durchgängig erheben; Basislauf, Vorschau, Druck, PDF-Handler, Status ohne Update und bewusste Updateaktion getrennt vergleichen. Destination/Zweck nachvollziehen, mit synthetischem Marker den Datenschutz prüfen, ohne Schutzfunktionen auszuschalten. Bis dahin kein echtes Postfach oder Produktivbelege. |
| SR-02 | **Hoch · Mustang-Freigabe blockiert** | Das buchstäblich vorhandene optionale `Mustang-CLI-2.26.0.jar` enthält Klassen und Metadaten von Jackson Core/Databind **2.22.2** sowie AssertJ **2.9.0**. Advisories: [CVE-2026-91777](https://github.com/advisories/GHSA-cxp5-3px4-pw24), [CVE-2026-91776](https://github.com/advisories/GHSA-wv8q-qhhj-9h54), [CVE-2026-89425](https://github.com/advisories/GHSA-7hhh-6rmp-j9qf), [CVE-2026-89407](https://github.com/advisories/GHSA-p6pp-m3f8-5c89), [CVE-2026-24400](https://github.com/advisories/GHSA-rqfh-9r24-8c9r). Erreichbarkeit aus der CLI und aus Rechnungen **nicht nachgewiesen**, keine Reproduktion versucht. Nicht im Setup enthalten. Mustang-Nutzung für echte Belege erst mit erneut geprüfter Upstream-Version bzw. mit dokumentiertem Ausschluss aus der Freigabe; kein ungeprüfter Einzel-JAR-Tausch. |
| SR-03 | **Hoch · PDF-Ressourcengrenze nicht nachgewiesen** | [HybridInvoice.cs](outlook/classic/src/HybridInvoice.cs) begrenzt das PDF vor dem Öffnen, prüft eingebettete Inhalte aber erst **nach** dem Aufruf der PdfPig-Extraktion. [Gepinnter PdfPig-Quellstand](https://github.com/UglyToad/PdfPig/blob/a7bb35662bbbf405efddad50aedc9bcdcf515afc/src/UglyToad.PdfPig/AdvancedPdfDocumentAccess.cs#L41-L81) decodiert vor den Viewer-Grenzen. Der Vergleich begrenzt angezeigte Seiten und Text, nicht alle internen Parserressourcen. Prozessgrenze schützt Outlook teilweise, nicht vor Host-Ressourcenverbrauch. Vor Freigabe für untrusted PDFs wirksames Speicher-/Zeitbudget und definiertes Abbrechen im Viewer-Pfad nachweisen. Nur harmlose Grenzfalltests. |
| SR-04 | **Mittel · lokale Validator-Vertrauenskette** | JAR und `scenarios.xml` sind gepinnt, aber lokale KoSIT-XSD/XSL-/Nebenressourcen und Java selbst werden zur Laufzeit nicht vollständig gegen ein Manifest geprüft. Installationshinweis verlangt vertrauenswürdiges Regelpaket, aber keine unabhängige Laufzeit-Netzsperre. Für den freigegebenen Validator: vollständigen Ressourcensatz mit Herkunft/Integrität betreiben und getrennten Offline-/Netznachweis liefern. |
| SR-05 | **Mittel · Build und Herausgebernachweis** | Hauptworkflows nutzen veränderliche Action-Tags, `windows-latest`, SDK-Kanäle und nicht exakt gepinnte APT-Tools; Standard-Checkout persistiert Credentials trotz Read-only-Rechten. Einige Integritätsprüfungen im Python-Build sind `assert` (mit Optimierung entfernbar). Kandidat unsigniert, kein unabhängiger bitidentischer Rebuild. Vor Release: Actions auf geprüfte SHAs, Credentials nicht persistieren, Toolversionen/Quellen attestieren, Integritätsfehler unbedingt abbrechen; Signierentscheidung dokumentieren und keine Windows-Warnungen umgehen. |
| SR-06 | **Mittel · lokale Belegkopien / Host-Weitergabe** | Tempdateien und WebView-Profil können bei Abbruch oder Dateisperre Reste behalten; externer PDF-Handler, Netzwerkdruck und bewusst gewählte Netzziele liegen außerhalb der App-Kontrolle. Ziel-PC-Tests mit lokalem Ziel, Standard-PDF-Programm und kontrolliertem Druck; auch Abbruch-/Cleanup-Fälle und Datenschutz-Hinweis zur WebView2-Runtime prüfen. |
| SR-07 | **Niedrig · Legacy-Herkunft nicht frisch von Hersteller bestätigt** | Legacy-XSL und Lizenz stimmen paket- und repo-intern bytegleich, frischer Herstellerabruf blockiert. Vor Veröffentlichung Herstellerbeleg anhand bestehender Provenienz bestätigen bzw. Legacy-Ressourcen bewusst aus dem deutschen Paket herausnehmen. Keine Abweichung im geprüften Artefakt gefunden. |

## Mindestnachweis für die praktische Sicherheitsabnahme

1. Kontrollierter Windows-PC mit Outlook Classic, Testprofil, aktiven Schutzfunktionen und ausschließlich synthetischen Rechnungen. Vorab SHA-256 mit **diesem** geprüften Build abgleichen; bei neuem Build Hash-/Signatur- und Defender-Prüfung erneut ausführen.
2. Prozessbasierte, kontinuierliche Ereignisaufzeichnung für Outlook/Add-in, Viewer, WebView2, Java und bewusst gestartete Browser-/PDF-/Druckprozesse. TCP/UDP, DNS, Zeitpunkt und Ziel erfassen, App-/OS-Basisverkehr separat messen. Kein Echtpostfach, kein Aufzeichnen persönlicher Inhalte, keine Sicherheitsmechanismen umgehen.
3. Ohne Updatefreigabe XML/PDF lesen, speichern, drucken und getrennt validieren; danach bewusste Updateprüfung separat. Für verschlüsselte Verbindungen gilt: Zuordnung per IP oder Prozessname allein beweist weder Inhalt noch Nichtübertragung. Jede unerwartete Verbindung klären und Ergebnis am exakt geprüften Binärstand protokollieren.
4. SR-01–SR-03 vor Freigabe schließen oder Umfang/Restgefahr ausdrücklich neu entscheiden. Ein grüner Build, eine bestätigte Microsoft-IP und ein Defender-Scan ohne Fund reichen allein nicht. **Keine Freigabe, kein Merge/Release, kein Produktcode geändert.**

## Nacharbeit für Prüfkandidat 1.1.1 (keine Freigabe)

Der oben dokumentierte Befund und die Hashes gelten für den historischen
Kandidaten **1.1.0**, nicht für die neue Setup-Datei.

- **SR-03:** PDF-XML-Extraktion und visuelle PDF-Vorschau laufen im lokalen
  Kindprozess mit Windows-Job-Grenzen. Der Job ist Ressourcenbegrenzung,
  keine Rechte- oder Netzwerk-Sandbox. Die Vorschau zeigt nur gerasterte
  Seiten; kein aktives PDF in WebView2. Der strukturierte Inhalt bleibt
  separat. Ein Abbruch im Gesamtprozess kann temporäre Dateien hinterlassen.
- **SR-02:** Mustang 2.26.0 wird nicht gestartet. Für Hybrid-PDF ist kein
  Konformitätsurteil verfügbar; Anzeige und visueller Vergleich bleiben
  möglich. XRechnung UBL/CII nutzt das explizit ausgewiesene lokale
  [KoSIT-Regelpaket](https://github.com/itplr-kosit/validator-configuration-xrechnung/releases/tag/v2026-08-31).
- **SR-01 bleibt offen:** Die isolierte Windows-Netzprüfung mit echtem
  Outlook ist in der [Testcheckliste](docs/OUTLOOK-TESTCHECKLISTE.md)
  beschrieben. Der zusätzliche CI-Defender-Scan bezieht sich auf den
  jeweiligen Workflow-Build, nicht auf den Mailanhang eines Nutzers.
- **Automatische Eingangsprüfung** wird nicht aktiviert. Voraussetzungen
  für die spätere Aktivierung stehen in [Issue #38](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/38).
  Aus Regelkonformität folgen weder Echtheit noch Zahlungssicherheit. Eine
  Formatprüfung bescheinigt auch nicht die Übereinstimmung der sichtbaren PDF
  mit der XML.

## 1.1.2: Regelwerks- und Berichtsnacharbeit

- Offizieller [Regelkatalog und Soll-Ist-Abgleich](docs/validation/RULE-INVENTORY.md).
  Die vorhandene KoSIT-Integration bleibt auf dem vollständig geprüften
  XRechnung-Bestand; EN 16931 1.3.17 dient als Vergleich, nicht als
  ungeprüft eingewechselter Regelsatz. Die amtliche IBAN-Warnung führt nicht
  zu einem künstlich ungültigen Beleg.
- Der [Hybrid-Nachweis](docs/VALIDIERUNG-HYBRID-NACHWEIS.md) ist eine
  reproduzierbare lokale Prüfung mit offiziellen synthetischen Testdateien.
  Geprüft sind BASIC WL, EN 16931 und EXTENDED für PDF/A-3b, XSD und
  Schematron. Nicht nachgewiesen sind die vollständigen Regeln zu
  PDF/XML-Metadaten und Anhängen, die übrigen offiziellen Profile, Defender
  und Netzverhalten des optionalen Werkzeugs auf Ziel-Windows. **Keine
  Hybrid-Validierung im Produkt aktiviert, kein Mustang-Aufruf.**
- CSV wird nur nach Nutzeraktion gespeichert; untrusted Zellen werden als
  Text ausgegeben. Keine automatische E-Mail- oder Dateifreigabe.
- [Regelpflege und lokaler Rückfall](docs/VALIDATION-RULE-MAINTENANCE.md):
  Manifest, Prüfsummen und Wochenvergleich. Die Action erstellt im
  Standardbranch gegebenenfalls ein Review-Issue; kein automatischer
  Download im Viewer, keine automatische Regeländerung und kein Release.
  Die Eingangsprüfung bleibt #38 und die Ziel-Windows-Abnahme #34.
