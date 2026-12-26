# BEE-SCHMIEDE E-Rechnung 1.5.0: technische Nachweise und offene Outlook-Abnahme

**Seit 13.12.2026 veröffentlicht, reale Outlook-Abnahme weiterhin offen.** [Originalrelease 1.5.0](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.0). Die Betreiberfreigabe ändert den Nachweisstand nicht. Geprüfter Quellstand: `30f105f06e33dbe693c35d4a5c9a88f88e08c681`. Der bestehende Offline-Installer hat weiterhin SHA-256 `a36a3be27ea7561f28bd4af17f21ea5cbd64c3dcd416d6c2dbeb29cf6bc7fa41`. Auf dem verfügbaren Windows-Agenten ist kein Outlook Classic auffindbar (x86-/x64-Erkennung: Exitcode 2). Der Negativtest ohne Outlook ist **kein** Nachweis einer Installation.

**Übernommen, nicht wiederholt:** 19 native Engine-Tests, 14 Prozessübergabetests, WebView2-/WinForms-Tests für x86 und x64, gezielte KoSIT-Nachweise, unabhängiges Review und Defender ohne Befund für den exakten Installer, die entpackte Setup-Datei und das native Paket. Keine neuen Programmänderungen oder neuen Builds.

## Noch ausstehende manuelle Abnahme

Vorbereitung: Für Outlook Classic x86 und x64 jeweils einen separaten Windows-x64-Teststand mit Snapshot nutzen. Office-Build und Bitness unter **Datei → Office-Konto → Info zu Outlook** festhalten. .NET Framework 4.8 und WebView2 Evergreen voraussetzen. Nur synthetische Rechnungen in einem isolierten Outlook-Profil verwenden. SHA-256 des heruntergeladenen Installers mit `Get-FileHash .\viewer-1.5.0-setup.exe -Algorithm SHA256` abgleichen. Der Installer ist nicht signiert; Windows-/Office-Schutzfunktionen nicht umgehen.

- [ ] **W1 – Erstinstallation, Upgrade, Rückfall, Deinstallation:** Aus sauberem Snapshot Outlook vollständig schließen und 1.5.0 offline installieren. In echtem Outlook Menüband und lokale Validierung prüfen. Separat aus einem Snapshot mit dem veröffentlichten 1.4.0-Setup: 1.4.0 samt Validatoren starten, denselben 1.5.0-Installer offline darüber installieren, Version und Validatoren prüfen; Outlook schließen, über **BEE-SCHMIEDE Outlook-Einrichtung → Vorherige Version wiederherstellen** zu 1.4.0 zurückkehren. Nach Neustart dieselbe Rechnung erneut validieren und alten Regelstand bestätigen. Snapshot mit 1.5.0 wiederherstellen, Outlook schließen und per **Installierte Apps** deinstallieren. Erwartet: Add-in/Reiter nach Outlook-Neustart weg; Mails, Anhänge und Originalexporte unverändert; keine Registrierung einer falschen Bitness. Version, Bitness und Beobachtung je Schritt erfassen.
- [ ] **W2 – Manueller Updatekanal:** Offline eine verständliche Meldung prüfen. Online soll 1.5.0 kein neueres passendes Release anbieten (solange kein neueres stabiles Release vorliegt); Entwürfe erscheinen nicht. Vom 1.4.0-Snapshot in echtem Outlook: 1.5.0 anbieten lassen, Download erst nach Klick, SHA-256 vor Ausführung, korrektes Warten auf Outlook-Ende und anschließend die tatsächlich installierte Version prüfen. Separat bereits technisch belegt: Der öffentliche Feed bot 1.5.0 dem ursprünglichen 1.4.0-Updater an, Download und SHA-256 stimmten. Eine tatsächliche Update-Installation in Outlook ist dadurch nicht belegt.
- [ ] **W3 – Menüband, Zuordnung und Vermerke:** Testmail zunächst nur auswählen und öffnen: kein Viewer-/Validatorstart, keine Änderung der Nachricht. **Rechnung anzeigen** darf nur anzeigen; **Rechnung prüfen** darf erst nach Klick prüfen. Zwischen zwei Mails und mehreren Anhängen wechseln, ohne dass ein altes Prüfergebnis der falschen Mail oder Datei zugeordnet wird. Einen Vermerk in einer bearbeitbaren Nur-Text-Testmail einmal abbrechen, einmal ausdrücklich bestätigen; geänderten Text und unveränderte Anhänge prüfen. Bei HTML/RTF nur Kopieren, bei geschützten/signierten Mails keine Änderung; niemals Senden auslösen.
- [ ] **W4 – Mehrfachanhänge und Vergleich:** Mails mit zwei UBL/CII-Rechnungen, zwei Hybrid-PDFs, gemischter Mail mit mehr als zwei Rechnungen und gewöhnlichem PDF/AGB, Scan ohne Text, beschädigter Datei und gleichnamigen Dateien unterschiedlichen Inhalts vorbereiten. Separat prüfen: byteidentische Dublette, passende/unpassende separate XML-Datei, eingebettetes und identisches/abweichendes separates XML, gleiche Rechnungsnummer bei verschiedenen Lieferanten, Korrektur/Gutschrift und abweichender Betrag. Einen gültigen, einen ungültigen und einen ungeprüften Anhang in derselben Mail belassen. Pro Eintrag anzeigen, prüfen und exportieren; Zuordnung von Original, Hash und Bericht abgleichen. Normale PDFs nicht als ZUGFeRD prüfen. Im Vergleich Teilung verschieben, nächste/vorherige PDF-Seite, Wechsel zurück zur Einzelansicht prüfen; visuelle Gegenüberstellung ist kein automatischer Inhaltsabgleich.
- [ ] **W5 – Ablage und Prüfnachweis:** Unter **Ablage einstellen** lokalen Standardordner und Namensschema wählen, Outlook neu starten und Vorauswahl prüfen. Für XRechnung/ZUGFeRD Sonderzeichen, fehlende Metadaten und einen bereits belegten Namen testen; fehlende oder schreibgeschützte Ordner müssen verständlich behandelt werden, manuelle Wahl und Zurücksetzen bleiben möglich. In einen leeren lokalen Test-Eingang exportieren (keine echte Belegschmiede-Instanz nötig). Hash des Originalexports mit dem Eingang sowie mit dem im Prüfbericht angegebenen Original-Hash vergleichen; Einzel-PDF und Paar-Export neben einer bestehenden Namenskollision testen. Keine gezielte Datei oder ein fremder Bericht darf überschrieben oder entfernt werden.
- [ ] **W6 – Native Oberfläche:** Bei 100 %, 125 %, 150 % und 200 % Windows-Skalierung und jeweils schmalem/breitem Fenster mit einer langen Rechnung testen: Menüband, Toolbar, Vergleich, Bericht, Fehlerdialog, Installer und Symbole. Mit Tab und Tastatur bis zu den Aktionen gelangen; Texte, Status und Beträge dürfen nicht abgeschnitten sein. Screenshots mit DPI und Outlook-Bitness beschriften. Vorhandene Renderer- und Berichtsbilder ersetzen keine native Outlook-/Setup-Abnahme.
- [ ] **W7 – Offline und Netzwerk:** In isoliertem Profil erst Outlook allein als Baseline, dann Mail-Auswahl, Anzeige, Vergleich und manuelle Validierung synthetischer Rechnungen separat beobachten. Zum Beispiel [Microsoft Process Monitor](https://learn.microsoft.com/en-us/sysinternals/downloads/procmon) verwenden: Prozessbaum und Netzwerkereignisse von Outlook, Viewer, zugehörigem WebView2 und Java nach PID und Zeitfenster markieren. Prozess, Zeitpunkt, Ziel und Anlass festhalten; unerwartete Ziele vor Freigabe einordnen. Eine sichtbare TCP/TLS-Verbindung allein beweist weder einen Belegupload noch dessen Abwesenheit. Mit getrenntem Netz müssen Anzeige, Vergleich und lokale Validierung weiter funktionieren. Danach bewusst einmal den Updatecheck aus W2 auslösen und getrennt protokollieren. Keine Schutzmechanismen deaktivieren und keine echten Daten mitschneiden.

Pro Prüfschritt: Version, Windows-/Outlook-Build und Bitness, verwendete synthetische Fixtures, Ergebnis (PASS/FAIL/NICHT GETESTET), Screenshot bzw. Protokoll und ggf. Artefakt-Hash vermerken.

## Entscheidung je Issue

| Issue | Vorhanden | Offen / Entscheidung |
|---|---|---|
| [#9](../../issues/9) | Unabhängige Codeprüfung, Negativtests und exakter Defender-Nachweis. Archivthemen liegen im separaten Belegschmiede-Repo. | W1/W7: reale Registrierung, Update/Rückfall und Netzwerkspur; daher offen; Veröffentlichung und technische Abnahme getrennt. |
| [#43](../../issues/43) | Menüband ist der abgestimmte Weg. Eine [angrenzende Formularregion](https://learn.microsoft.com/en-us/office/vba/outlook/concepts/creating-form-regions/specify-the-location-of-a-form-region-in-a-custom-form) wäre eine separate Integration, kein beliebiger Ribbon-Einschub oberhalb der E-Mail. HTML/RTF bleibt kopierbar. | **Menüband reicht für den Umfang von 1.5.0**, sobald W3 bestanden ist. Keine neue Integration für diese Version; Issue offen. |
| [#64](../../issues/64) | Lokaler Standardordner, Namensschema und bytegleiche Originalablage gezielt getestet; Wahl eines lokalen Übergabeordners ohne Archivkopplung möglich. | W3/W5: Neustart, Problemordner, Hash/Prüfbericht und echte Outlook-Zuordnung ungeprüft. Status folgt #43. |
| [#65](../../issues/65) | [PoC mit offiziellen UBL-, Gutschrift- und CII-Beispielen](VIEWER-150-DEPENDENCIES.md) und begründetes No-Go für die rohe HTML-Ausgabe mit aktiven Inhalten. | **PoC reicht für die Entscheidung, nicht für Integration.** Bestehender sicherer Renderer bleibt für 1.5.0. PoC als Entscheidung abgeschlossen. Keine Integration und keine Aussage über vollständige Profilabdeckung. |
| [#66](../../issues/66) | Vorher-/Nachher-Bilder für Rechnungsansicht und Prüfbericht, native Vorschau-Smokes. | W4/W6: reale Menüband-/Setup-/Vergleichsansicht, Fokus und native DPI offen. |
| [#67](../../issues/67) | Einzelfallbindung, gemischte Übergaben, fehlender Anhang, Dubletten und konservative Zuordnung lokal geprüft. | W3/W4/W5: vollständige Outlook-Matrix und richtige Ergebnis-/Exportbindung im echten Profil offen. |

#65 ist als PoC-Entscheidung abgeschlossen. #9, #43, #64, #66 und #67 bleiben zur praktischen Abnahme offen; #38 bleibt zurückgestellt.

## Corporate-Design-Abgleich

Das [offizielle BEE-SCHMIEDE-Original](https://bee-schmiede.de/android-chrome-512x512.png) und die Datei in Belegschmiede stimmen bytegleich überein (SHA-256 `955bb49ac1453ab9e451dfd8ebc3c7fed2539f7cb15fe0f938e90b5b1a84955e`). Dieses Original ersetzt im README das bislang als Markenlogo gezeigte Aktionsicon. Viewer und Belegschmiede verwenden bytegleich dieselbe Windows-ICO-Datei (SHA-256 `39119fc904367417ca04d0889fc632eb48654b27c6b616f06303fb3b1e7c008d`) für Programm und Setup.

Prüfbericht und Viewer nutzen Segoe UI bzw. Windows-Standards, Papierteint, Tintenfarbe und Messingakzente. Kontrastmodus bleibt nativ; Status ist durch Text unterscheidbar. Die blaue Lupe für „Rechnung anzeigen“ und Statushaken sind eigenständige, bewusst erhaltene Aktionssymbole. Keine Neugestaltung oder erfundene Sekundäricons; echte Menüband-/Setup-/Vergleichsansicht und Skalierung bleiben W4/W6.

## Belegvisier 1.5.1 (früherer Entwurf)

Für das veröffentlichte Paket gilt ausschließlich der [neue Paket- und Lizenznachweis](FERD-71-PAKETLIZENZ.md). Hash und Release-Entscheidung des früheren Entwurfs sind unten nur historisch dokumentiert.

**E-Rechnungen im Blick.** Belegvisier ist der neue Name des Outlook-Add-ins von BEE-SCHMIEDE, neben Belegschmiede und Schlüsselwerk. Produktname, Menüband, Fenster, Prüfberichte, Einrichtung, Update-Dialoge und Windows-Programmeintrag sind auf den neuen Stand gebracht. Neues Icon: Blatt und Fadenkreuz in Messing/Papier auf dunklem Grund, analog zur Produktfamilie. Original-Logo im README und in der Viewer-Hilfe; Status- und Aktionsglyphen bleiben erkennbar. Keine Änderung an Originaldateien, neutralen HTML-Exporten oder Rechnungsausdruck durch die Umbenennung. Der alte Vermerkmarker bleibt für die Wiedererkennung bereits gespeicherter Vermerke erhalten.

**Kompatibilität:** CLSID, ProgID, Ablage-/Registry-Pfade, Deinstallationsschlüssel, Wartungsverknüpfung, Repository, Release-Tag- und Asset-Schema bleiben unverändert. Damit gibt es keinen Anlass für eine zweite Installation. Die vorhandene Startmenü-Verknüpfung **BEE-SCHMIEDE Outlook-Einrichtung** ist bewusst dieselbe, damit Upgrade und Rückfall keine zweite Verknüpfung erzeugen. Das veröffentlichte Paket 1.5.0 bleibt unverändert.

**Wartungsfixes aus dem bisherigen 1.5.1 übernommen:** Update-Temporärdateien gezielt aufräumen, alte und fremde Verzeichnisse nicht pauschal löschen, native Setup-Fehler ohne blockierenden Dialog melden und Windows-Wartungsregistrierung nicht fälschlich als erfolgreich ausgeben. Darüber hinaus kein bestätigter Funktionsfehler, der eine weitere Verhaltensänderung für die Umbenennung erfordert. Die Windows-Programmliste erhält das Belegvisier-Symbol.

**Regelstand:** [Abhängigkeiten](VIEWER-150-DEPENDENCIES.md) und Validatoren unverändert. [ZUGFeRD 2.6](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-26-deutsch) / Factur-X 1.10 gilt ab 04.01.2027. Nutzen: aktualisierte Regeln und Codelisten, unter anderem Bruttorechnungen im Profil EXTENDED. Aufwand: kein neuer Renderer, aber lizenzierter Paketumfang, getrennte Fixierung der Regeln sowie positive und negative Tests für alle fünf Profile, alte Hybrid-PDFs und Summen. Deshalb keine ungeprüfte Übernahme.

**Zusatz zu W1–W2 (1.5.0 → 1.5.1):**
1. In einem separaten Outlook-Classic-Snapshot 1.5.0 installieren. Ablageordner und Namensschema setzen. Testmail mit Rechnungsoriginal und vorhandenem Prüfvermerk bereithalten. Programmeintrag und Outlook-Add-in sowie deren Anzahl erfassen.
2. Im 1.5.0-Menüband **E-Rechnungen → Nach Updates suchen** muss 1.5.1 als Entwurf unsichtbar bleiben. Vor Veröffentlichung das Upgrade mit dem geprüften lokalen Draft-Installer bei geschlossenem Outlook ausführen; den öffentlichen Download mit dem Menüband und SHA-256 erst nach ausdrücklicher Freigabe auf einem Testsystem abnehmen.
3. Outlook neu starten. Erwartet: genau ein Reiter **Belegvisier**, eine Registrierung, ein Programmeintrag und unveränderte Ablage/Optionen. Originale per SHA-256 vergleichen; historischen Prüfvermerk nicht doppelt schreiben. Anzeige, Prüfung, Export und Help-/Update-Dialoge an synthetischer Rechnung prüfen.
4. Über **BEE-SCHMIEDE Outlook-Einrichtung → Vorherige Version wiederherstellen** zu 1.5.0 zurückkehren. Gleiches Original erneut lokal prüfen, danach 1.5.1 wiederherstellen und über **Installierte Apps** deinstallieren. Erwartet: Outlook-Integration entfernt; Mails, Anhänge, Einstellungen und belegte Paketkopien bleiben erhalten. Auf beiden Outlook-Bitnessen W3–W7 ergänzen.

**Freigabe bleibt offen:** Outlook Classic fehlt lokal; Eintrag, Upgrade/Registrierung, Rückfall, tatsächliche Deinstallation, DPI und Netzwerkspur in echtem Outlook sind nicht belegt. Vor Veröffentlichung [#71](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/71) und die abschließende [Markenrecherche](https://www.dpma.de/recherchieren/schutzrechte-recherchieren/marken-recherchieren) einschließlich DPMA, EUIPO, WIPO, ähnlicher Namen und einschlägiger Waren/Dienstleistungen klären. Der bisherige Internet-Schnellcheck ersetzt keine Freigabe. Kein öffentliches Update.

### Lokale Prüfnachweise

- Paketquellstand: `b1bf1b12d5e1f6200082efbd6bee75ee3b805944`; Installer SHA-256: `4e37ec83ffa242758f1e59ce69ee3e0b5cec78760a54368ed262cf709fd63037`.
- 19 Engine- und 14 Übergabetests, Setup-Erkennung, COM-/Menüband-Testdoubles, WebView2, lokale Worker und Berichte auf x86/x64 bestanden. Exakter NSIS-Installer: deutscher Produktname/Hersteller und ohne Outlook erwarteter Exit 2; beobachtete Registrierungs- und Einstellungswerte unverändert.
- Upgrade-Vertrag: Aus dem veröffentlichten, SHA-geprüften 1.5.0-Setup extrahierter Updater ignoriert einen simulierten Entwurf, erkennt denselben Eintrag als simulierten stabilen Release, bestimmt Installer- und SHA-URL unverändert und bestätigt die Prüfsumme des neuen EXE. Keine Umleitung des echten Updatekanals und kein echtes Upgrade in Outlook. COM-Kennungen, Ablageschlüssel und der Vermerkmarker wurden an beiden Binärständen verglichen.
- Neutrale HTML-Ausgabe für synthetische FatturaPA und CII war bytegleich zu 1.5.0. Original-Export- und Kollisionsregressionen bestanden. Eingebettetes BEE-SCHMIEDE-Logo und Produkticon stimmen mit den geprüften Quelldateien überein.
- Microsoft Defender (1.465.69.0, Echtzeitschutz aktiv): exakter Installer, entpackter Installer und natives Paket vollständig und ohne Fund im Scanzeitraum geprüft. Die sechs nativen Windows-Komponenten im Installer entsprechen dem ZIP-Payload bytegenau.

## Freigabeprüfung vom 13.12.2026

Historische Prüfung des ursprünglichen Entwurfs mit vollständigem ZIP. Maßgeblich für den bereinigten Stand ist der [Lizenz- und Freigabenachtrag #71](FERD-71-PAKETLIZENZ.md).

**Entscheidung: 1.5.1 bleibt unveröffentlicht.** Die ausstehende Praxisabnahme in Outlook Classic ist vom Betreiber als Restrisiko für eine spätere Veröffentlichung akzeptiert, bleibt aber sachlich offen (W1–W7). Der konkrete Blocker für diesen Installer ist [#71: FeRD-Weitergabe](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/71).

### Namensabgleich

Öffentlich auffindbare Produkt- und Kennzeichenrecherche nach Belegvisier, Beleg Visier, Beleg-Visier, Belegvisor und Rechnungsvisier: kein konkreter identischer Gegenfund. Das thematisch ähnliche US-Angebot [InvoiceVisor](https://invoicevisor.com/) ist ein anderes Zeichen; allein aus dem Angebot folgt kein belegter Konflikt in Deutschland oder der EU. Nicht eingetragene geschäftliche Kennzeichen lassen sich damit nicht ausschließen.

[DPMAregister](https://register.dpma.de/DPMAregister/marke/basis) war aufrufbar, lieferte für die abgefragten Wortvarianten und die Abfrage mit Nizza 9/42 aber keine auswertbare Trefferliste. [EUIPO eSearch plus](https://euipo.europa.eu/eSearch/) und [TMview](https://www.tmdn.org/tmview/welcome) lieferten über die verfügbaren Zugänge keine belastbaren Registerergebnisse. **Das sind keine bestätigten Nulltreffer.** Die direkte Recherche nach Identität und Ähnlichkeit in Klasse 9 (herunterladbare Software) und 42 (Software-/IT-Dienstleistungen) mit Schutzwirkung in Deutschland/EU bleibt vor Freigabe nachzuholen. Klassen sind Suchhilfen, keine rechtlichen Grenzen; Waren/Dienstleistungen und etwaige ältere Kennzeichen einzeln prüfen. Maßstab: [DPMA-Recherchehinweise](https://www.dpma.de/recherchieren/schutzrechte-recherchieren/marken-recherchieren).

### Lizenzprüfung am exakten Installer

Aus dem geprüften NSIS-Installer extrahiert: vollständiges **ZUGFeRD 2.5.2-DE-Infopaket** (29.295.424 Bytes, 348 ZIP-Einträge einschließlich Verzeichnissen, SHA-256 `4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e`), bytegleich zum gepinnten Repo-Bestand. Es enthält neben den 30 vom Viewer benötigten Regeldateien auch Dokumentation, Muster und Logo-Dateien.

- Die [FeRD-Nutzungsbedingungen](https://www.ferd-net.de/ueber-uns/ressourcen-1/veroeffentlichungen/haftungsausschluss-und-nutzungsrechte) erlauben die kommerzielle Implementierung des Standards und weisen Schema/Schematron ausdrücklich [Apache 2.0](https://www.apache.org/licenses/LICENSE-2.0) zu. Bei Verteilung dieser Artefakte sind insbesondere Lizenztext, einschlägige Vermerke und ggf. NOTICE zu berücksichtigen; eigene Änderungen sind kenntlich zu machen. Aus der technischen Lizenz folgt keine Logo-/Markenfreigabe. FeRD behandelt Spezifikation und Logo separat und nennt zudem einen sichtbaren Herkunfts-/Erlaubnishinweis bei Ableitungen aus der DIN/CEN-Veröffentlichung.
- Die XSLT benötigen pro Profil eine XML-CodeDB. Für drei gibt es bytegleiche FNFE-Referenzen mit Apache-2.0-Nachweis; für MINIMUM und BASIC fehlt ein dateibezogener Nachweis. Die zwei Dateien sind funktional erforderlich; weder stillschweigend entfernen noch aus der Lizenz des aufrufenden XSLT automatisch ableiten.
- Für die unveränderte öffentliche Weitergabe des vollständigen ZIP einschließlich Spezifikation, Mustern und Logos fehlt die entsprechende Rechtekette. Ein zusätzlicher Hinweis in den Release Notes ersetzt sie nicht. Nächster Schritt: Rechteinhaber um ausdrücklichen Nachweis bitten oder auf die nachweislich freigegebenen 30 Dateien mit vollständigen Hinweisen umstellen und dann gezielt alle fünf Profile prüfen. Kein Neubau und keine Weitergabe des betroffenen Installers in dieser Runde. Keine Aussage über die Rechtmäßigkeit des früheren Releases.

Der Paketcommit `b1bf1b12d5e1f6200082efbd6bee75ee3b805944`, Version 1.5.1 und Installer-SHA stimmen mit dem Entwurf überein. Der vorhandene 1.5.0-Updater-Nachweis bleibt ein Test mit simulierten Release-Daten; der öffentliche Feed bleibt bei 1.5.0, kein 1.5.1-Download für die Öffentlichkeit. Wartungsmodus: nur tatsächliche Fehler, Sicherheitsprobleme, nötige Aktualisierungen oder ausdrücklich beauftragte Erweiterungen.

---

## Belegvisier 1.5.2 (unveröffentlichter Draft-Kandidat)

**Stand: 20.12.2026 · Draft (`viewer-v1.5.2`) – keine Freigabe und kein öffentliches Update.** Das aktuelle veröffentlichte Release bleibt [Belegvisier 1.5.1](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.1).

### Artefakte & Prüfsummen
- Offline-Installer (`viewer-1.5.2-setup.exe`, 65.719.359 Bytes, NSIS 3.13): SHA-256 `254cb52a0ded0750bafff5f6d19270c88ddf0e3d6d6221bc00c8736b0b36e8aa`
- Natives Windows-Paket (`viewer-1.5.2-windows.zip`): SHA-256 `b1577aaa362cc43a117a9977b73e6e677e40125b555764507aae114ab7ebb361`
- `outlook/classic/validators/HybridXmlCheck.java` (LF, im Build verifiziert): SHA-256 `7e64f4f4a4e41c505b4230bd3f0bb5e64dbc73d054dd634f05293df025444c0c`

### Gebündelte lokale Nachweise (nach Behebung der Review-Befunde)
- **Unabhängiges Code- & Sicherheitsreview:** 1 High- (XMP-vs-XML-Abgleich für Hybrid-`XRECHNUNG`), 8 Medium- (900-KiB-Reportbudget in `HybridXmlCheck.java`, `ValidationOverview`-Zuordnung für Hybrid-`XRECHNUNG`, Skonto-`#BASISBETRAG=`/Überlaufschutz, CII-BT-89-Pfad, robusteres `SuggestSeparateXml` mit Währungs- und Mehrwort-Lieferantenabgleich, isolierte BG-24-Fehlerbehandlung, UNC-/Reparse-Schutz bei Drag & Drop / `LoadLocalFiles`, Thread-Sicherheit & `LastReport`-Reset) sowie gezielte Low-Befunde behoben und gezielt nachgetestet.
- **`python tools/test_validation_maintenance.py`:** 7/7 bestanden.
- **`PortableTests.csproj`:** bestanden (inkl. 6 Overview- und 18 German-XML-Checks).
- **`python outlook/classic/scripts/build.py` (x86 & x64):** `0 Warning(s), 0 Error(s)`, inkl. `HelperSha`-Check, `SetupDetectionTests`, `ComStartupTests` (inkl. DispId `113` / `GetNoteEnabled`), `AttachmentCollectionTests`, `OutlookCheckStatusTests`, `--startup-test`, `test_pdf_raster.py`, `BoundedPdfWorkerTests`, `BoundedJavaWorkerTests`, `ValidationReportDialogTests` (in Session `0` nicht-modal über `Application.Run(form)`) und `InvoiceEngineTests` (19/19).
- **`test_handoff.py`:** 14/14 bestanden (x86 & x64).
- **`test_hybrid_xml_sidecar.py`:** 12/12 bestanden (alle 30 Laufzeitregeln bytegleich, alle 5 FeRD-Profile gültig, `location` + `message` bei `BR-CO-16`, Bericht `< 1 MiB`).
- **`test_preview.py`:** x64 und x86 bestanden (`Belegvisier 1.5.2`, `1028×676`).
- **Metadaten:** alle 6 nativen Payloads (`OutlookPreview.exe`, `OutlookSetup.exe`, `EInvoiceViewer.Outlook.dll` für x86/x64) weisen `Belegvisier` / `BEE-SCHMIEDE` / `1.5.2.0` aus.
- **Microsoft Defender (`1.1.26110.10`, Signaturen `1.467.87.0`, Echtzeitschutz aktiv):** `installer`, `setup-extracted` (343 Dateien / 120.637.869 Bytes) und `native-payload` ohne Befund abgeschlossen (`Exitcode 0`).

### Weiterhin offen (getrennt ausgewiesen)
- Praktische Outlook-Classic-Abnahme **W1–W7** auf echtem x86-/x64-Outlook (inkl. `ShowDialog` im interaktiven Betrieb, `GetNoteEnabled` im Ribbon, DPI-Skalierung und Process-Monitor-Netzwerkspur).
- **ZUGFeRD 2.6 / Factur-X 1.10 (ab 04.01.2027):** erfordert einen manuellen Download bei FeRD; bestehender 2.5.2-Regelsatz bleibt unverändert.
- Fehlende Authenticode-Signatur und nicht vollständiger amtlicher DPMA-/EUIPO-Markenabgleich.
- **#73** (Mustang 2.27.0): bewertet und geschlossen (nicht in der Laufzeit erforderlich). **#38** bleibt zurückgestellt.

---

## Belegvisier 1.7.0 (veröffentlichtes Release)

**Stand: 26.12.2026 · Veröffentlichtes Release (`viewer-v1.7.0`) nach Betreiberfreigabe.** Rückfallstände bleiben [Belegvisier 1.6.0](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.6.0) und [Belegvisier 1.5.1](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.1). Die praktische Outlook-Classic-Abnahme bleibt getrennt als offen ausgewiesen.

### Artefakte & Prüfsummen
- Offline-Installer (`viewer-1.7.0-setup.exe`, 67.018.728 Bytes, NSIS 3.13): SHA-256 `722332f124211bc23bf984474af5e13bd4c07b57f2fe36bc35cd93fef1cdf869`
- Natives Windows-Paket (`viewer-1.7.0-windows.zip`, 77.831.890 Bytes): SHA-256 `cf7268f84aaa1b736a29da053347affd725ac96b5854a463b5948e2b5a066104`

### Gebündelte lokale Nachweise
- **Umgesetzte Issues:** `#74` (Signaturbilder-/Anhangsfilter & bevorzugte Rechnungsauswahl), `#75` (3-Gruppen-Outlook-Menüband, 4 Split-Buttons, BEE-SCHMIEDE-Vektor-Icons, DispIds `119`–`122`), `#76` (optionale Ausgangsprüfung `ItemSend` mit Standard `OutgoingCheckMode = 0` & Compose-Ribbon), `#77` (vereinheitlichter 3-Tab-Viewer mit Inline-Prüfbericht, Live-Lesebereichsleiste & Erststart-Willkommensbanner), `#78` (`PDFsharp 6.2.4` MIT – bewusst nicht `6.5+`/AGPL – für bytegleiche Mail-PDF-Anhangseinbettung & PDF/A-2b-Prüfberichte) und `#79` (lokale synthetische Beispiel-Testmails nur per `Save()`, niemals `Send()`).
- **Risikobasiertes Code-Review & Härtung:** Bindungs-Redirects explizit in `outlook/classic/App.config` mit `AutoGenerateBindingRedirects=false` (kein fehlerhafter `System.Runtime -> 8.0.0.0`-Redirect für `Windows.Data.Pdf`, kein `MSB3277`), `doc.SetPdfA()`-PDF/UA-Fehler durch kontrollierte XMP-Erweiterung und XRef-/startxref-Neuberechnung ersetzt, `CollectExtraAttachmentsForPdf` schützt gleichnamige Nicht-Rechnungsanhänge, `titleFont` und `boldFont` werden deterministisch freigegeben, `EInvoiceViewer.Outlook.dll` bleibt strikt C# 5 ohne `System.Xml`/`System.Security`/`WebView2`/`PdfSharp`.
- **`python tools/test_validation_maintenance.py`:** 7/7 bestanden.
- **`dotnet run --project outlook/classic/tests/PortableTests.csproj`:** bestanden (inkl. `OutgoingCheckMode`- und `PdfPostProcessor`-Tests).
- **`python outlook/classic/scripts/build.py` (x86 & x64):** `0 Warning(s), 0 Error(s)`, inkl. `SetupDetectionTests`, `ComStartupTests` (DispIds `101`–`122` & 20 `IPictureDisp`-Icons), `AttachmentCollectionTests` (CID/Hidden-Filter, `CreateSampleTestMails`-Mock ohne `Send()`, `EvaluateOutgoingCheck`), `OutlookCheckStatusTests`, `test_pdf_raster.py`, `BoundedPdfWorkerTests`, `BoundedJavaWorkerTests`, `ValidationReportDialogTests` (inkl. `TestReadingPaneBar`), `InvoiceEngineTests` (20/20 inkl. `.NET 4.8` PDFsharp-Roundtrip) und WinForms-`--startup-test`.
- **`test_handoff.py`:** 14/14 bestanden (x86 & x64).
- **`test_hybrid_xml_sidecar.py`:** 12/12 bestanden (alle 30 Laufzeitregeln bytegleich).
- **`test_preview.py`:** x64 und x86 bestanden (`Belegvisier 1.7.0`).
- **`veraPDF 1.30.4` PDF/A-2b** (auf vom nativen `x64/OutlookPreview.exe` erzeugtem Bericht): `isCompliant="true"`, `passedRules="144"`, `failedRules="0"`, `passedChecks="2090"`, `failedChecks="0"`.
- **Metadaten:** alle 6 nativen Payloads (`OutlookPreview.exe`, `OutlookSetup.exe`, `EInvoiceViewer.Outlook.dll` für x86/x64) weisen `Belegvisier` / `BEE-SCHMIEDE` / `1.7.0.0` aus.
- **`OutlookSetup.exe --probe`:** Exitcode `2` (erwartet, da kein Outlook Classic auf dem Build-Host installiert ist).
- **Microsoft Defender (`1.1.26110.10`, Signaturen `1.467.178.0`, Echtzeitschutz aktiv):** `installer`, `setup-extracted` (373 Dateien / 126.783.998 Bytes) und `native-payload` ohne Befund abgeschlossen (`Exitcode 0`). Hinweis: Die temporäre Scan-Kopie unter `%TEMP%\viewer-scan-d338b5b3fe6c49bdbc45885ee001d255` konnte nicht vollständig gelöscht werden; Scanergebnisse bleiben unverändert.

### Weiterhin offen (getrennt ausgewiesen)
- Praktische Outlook-Classic-Abnahme **W1–W7** auf echtem x86-/x64-Outlook inkl. der neuen 1.7.0-Funktionen (3-Gruppen-Ribbon/Icons, Live-Lesebereich, Dunkelmodus/Hochkontrast/DPI, Beispiel-Testmails ohne Versand, optionale `ItemSend`-Ausgangsprüfung & Compose-Ribbon, Inline-Prüfbericht und Mail-PDF mit eingebetteten Anlagen).
- Fehlende Authenticode-Signatur und nicht vollständiger amtlicher DPMA-/EUIPO-Markenabgleich.
- **ZUGFeRD 2.6 / Factur-X 1.10 (ab 04.01.2027):** getrennte Wartungsentscheidung nach manuellem Download bei FeRD.
- **#38** bleibt zurückgestellt (`AutomaticMonitoring = false` als Standard).
