# Praktische Abnahme: E-Rechnungsviewer für Outlook Classic

**Status aller Windows-Tests unten: OFFEN / NICHT AUSGEFÜHRT.** Automatisierte Befunde gehören in den jeweiligen PR, nicht als Ersatz in diese Tabelle.

Vor jedem Lauf Windows-Version, Outlook-Version/-Bitness, WebView2-Version, Paketversion, Commit und Prüfsumme notieren. Nur synthetische Belege und ein separates Testprofil nutzen. Bei Startfehler Add-in mit dem Setup entfernen, keine Office-Sperren umgehen, bereinigte Diagnose sichern. Freigabe und Release erst nach dokumentierter Abnahme.

| ID | Voraussetzung | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W01 | Sauberes Windows mit Outlook Classic, .NET Framework 4.8, WebView2; x86 und x64 jeweils separat | Passendes Paket prüfen, Outlook schließen, als Standardnutzer installieren, mit falscher Bitness sowie ohne Runtime gegenprüfen | Richtige Installation ohne unnötige Rechte; fehlende Voraussetzungen oder Konflikte verständlich; keine Mailänderung | Offen |
| W02 | Add-in registriert, Outlook-Testprofil | Kalt starten, beenden und mehrfach neu öffnen; auch mit vorhandenen Add-ins prüfen | Kein Hänger/Absturz, Add-in bleibt aktiv, keine Start- oder Netzarbeit des Viewers | Offen |
| W03 | E-Mail in Liste und separat geöffnet | In Explorer und Inspector „E-Rechnungen → Rechnung anzeigen“ wählen, Mail wechseln, Mehrfachauswahl probieren | Deutsches Menü; richtiger Kontext; Mehrfachauswahl verständlich abgelehnt | Offen |
| W04 | Synthetisches UBL Invoice, UBL CreditNote und CII | Anhänge öffnen und Felder mit Original vergleichen | Nummer, Parteien, Positionen, Steuer, Summen, Währung und Zahlung korrekt, Gutschrift gekennzeichnet | Offen |
| W05 | Synthetische ZUGFeRD-/Factur-X-PDFs und normale PDFs | Strukturierte Ansicht prüfen, PDF-Original manuell speichern/öffnen, Hash vergleichen | Hybrid und normales PDF unterscheidbar, Original unverändert, XML bleibt maßgebliche Darstellung | Offen |
| W06 | Mail mit mehreren Anhängen, verschachtelter Test-EML und irrelevantem Anhang | Viewer öffnen und zwischen Rechnungen wechseln | Gültige Rechnungen auswählbar, kein falsches Dokument und keine automatische Dateiausführung | Offen |
| W07 | Nicht unterstütztes Format, beschädigtes XML/PDF und übergroße harmlose Datei | Nacheinander öffnen, danach gültige Rechnung öffnen | Begrenzte Verarbeitung; verständlicher Fehler; Outlook und Vorschau anschließend nutzbar | Offen |
| W08 | Mehrseitige synthetische Rechnung | Darstellung vergleichen, Druckvorschau, Abbruch, erneutes Drucken und Seitenanzahl prüfen | Nur ausgewählter Beleg, vollständig und ohne abgeschnittene Positionen | Offen |
| W09 | Lokal verfügbare Testmail, Netz getrennt | Outlook starten, vorhandenen Anhang öffnen und drucken; manuelle Updateprüfung ohne Netz versuchen | Rechnungsfunktion offline; Updatefehler verständlich, blockiert nichts | Offen |
| W10 | Installierte Testversion und definierte Release-Testdaten | Manuell Updates prüfen; neuer/gleich/älter, falsches Produkt, Prerelease, Rate-Limit, Timeout testen | Nur passende neue Version; sicherer Browserlink; kein automatischer Download; Hintergrund standardmäßig aus | Offen |
| W11 | Zwei aufeinanderfolgende Pakete, altes installiert | Updatehinweis öffnen, neues Paket bewusst herunterladen, Outlook schließen, installieren und neu starten | Nur eine Fork-Registrierung; Version korrekt; Einstellungen und Mails erhalten | Offen |
| W12 | Upgrade erfolgreich, altes geprüftes Paket vorhanden | Outlook schließen, dokumentierten Rückfall durchführen, danach deinstallieren | Vorversion funktioniert; Entfernung beseitigt Integration; keine Mail-/Anhangsänderung | Offen |
| W13 | Isoliertes Testprofil; bereinigte Diagnose; Netzwerkbeobachtung | Inhalt mit harmlosem Markup, XML mit DTD-Deklaration ohne externe Ziele, normale Fehlermeldungen, temporäre Dateien und Updateverbindung prüfen | Kein aktiver Inhalt, DTD abgewiesen, keine Rechnungsdaten im Netz oder Log, Temp-Bereinigung; nur ausdrücklich erlaubte Release-Metadatenabfrage | Offen |

## Automatisierte Nachweise vor der praktischen Abnahme

- Auf Linux ausgeführt: 18/18 JavaScript-Regressionstests; XPI-Kontrollbuild und Prüfsumme. Das ist keine Outlook-Ausführung.
- `dotnet run --project outlook/classic/tests/PortableTests.csproj`: 8 XML-, 6 PDF-, 6 Versions-/Filter- und 7 simulierte HTTP-Prüfungen. Kein Live-Update und kein Outlook.
- Viewer-Quellen mit .NET-Framework-4.8-Referenzassemblies, geprüftem WebView2-SDK und getrennten Build-Verzeichnissen x86/x64 kreuzkompiliert; PE-Architekturen geprüft. Setup und COM-Brücke kompiliert. NuGet-Prüfung der Viewer-Pakete zeigte keine bekannten Schwachstellen in den abgefragten Quellen; dies ersetzt keine Prüfung des PDF-Parsers oder Office-Betriebs.
- Windows-Runner: Der Workflow kann Build, native Testprozesse, Handoff und ZIP-Artefakt prüfen. Selbst ein grüner Lauf ist **kein** Starttest in echtem Outlook und ersetzt keinen der manuellen Punkte oben.
- W07/W13: Grenze der PDF-Verarbeitung separat prüfen. Die Eingangsdatei, die Anzahl der Anhänge und das ausgelesene XML sind begrenzt; eine harte Obergrenze für jede interne Dekompression des PDF-Parsers ist nicht nachgewiesen. Die PDF-Verarbeitung läuft außerhalb Outlooks.

## Ergänzung #22 – Originalrechnung speichern

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W14 | UBL/CII XML mit BOM/Zeilenenden, ZUGFeRD-/Factur-X-PDF, unterstütztes P7M, mehrere Rechnungen | Jeweils auswählen, „Original speichern“ betätigen und exportierte Bytes/Hashes mit dem Eingangsanhang vergleichen; WebView2-Fehler separat prüfen | Gewählte Originaldatei bytegleich, auch vollständiges Hybrid-PDF und CMS-Hülle; keine Neu-Serialisierung; keine Änderung von Mail oder Anhang | Offen |
| W15 | Schreibbarer und nicht schreibbarer Zielordner, vorhandene Zieldatei | Dialog abbrechen; danach speichern, denselben Namen erneut auswählen und Schreibfehler simulieren | Abbruch ohne Datei, Erfolgsmeldung nur nach Abschluss, bestehende Datei bleibt unverändert, verständliche Fehler, kein sichtbarer Teilbeleg | Offen |

#22 ergänzt native Regressionstests für XML/CMS-Originale, Kollisionsschutz und Schreibfehler. Testausführung für diesen Branch noch offen; bestehende CI-Ergebnisse des Vorgänger-PR gelten nicht als Nachweis für #22.

## Ergänzung #26 – Outlook-Kompatibilität und Sprache

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W16 | Windows 11, Microsoft 365 Classic / Outlook 2024, jeweils x86/x64 soweit verfügbar | Echte EXE/Office-Version und Bitness notieren; Standardinstallation, Click-to-Run, fehlender App-Paths-Eintrag, falsche Bitness, nur neues Outlook und unklare Installationen prüfen | Richtige Architektur; eindeutiger deutscher Abbruch bei nicht unterstützter/mehrdeutiger Installation; keine falsche COM-Registrierung | Offen |
| W17 | Ziel-Outlook mit Testprofil und üblichen weiteren Add-ins | Wiederholter Kaltstart/Shutdown, mehrere Explorer/Inspector-Fenster, Offline-/Exchange-Anhänge, Fehler im Viewer, Office-Update; Startzeit mit/ohne Add-in protokollieren | Keine Abstürze, unerwarteten Hänger oder erzwungene Reaktivierung; Viewerfehler beeinträchtigt Mailbetrieb nicht; sichere Entfernung/Rückfall möglich | Offen |
| W18 | Deutsche XML-/PDF-/EML- und Fehler-Fixtures, installierter Viewer | Menüs, Setup, Speichern, Fehler, Diagnosedialog, Update, Hilfe und ausgelieferte Nutzerdateien prüfen | Deutscher Standardpfad; keine italienischen Bedienmeldungen; Legacy-FatturaPA-Darstellung und Originalinhalte ausdrücklich getrennt | Offen |

Weitere ältere Outlook-Versionen nur als Best-effort mit tatsächlichem Nachweis aufführen. Synthetische PE-Tests ersetzen weder Registry-Integration auf realen Installationen noch echte Outlook-Starts. Windows-CI des Vorgängers #28 war grün (Run 48534106285). Den neuen Test für zwei gleich-bittige Installationen separat im Folge-PR prüfen. W16: den erkannten EXE-Build mit Datei → Office-Konto → Info zu Outlook abgleichen; die klassische Installationsvariante zusätzlich notieren.


## Ergänzung #23 – manueller PDF/XML-Vergleich

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W19 | Hybridrechnungen mit gleichen und abweichenden Beträgen; ein PDF mit reinem Scan | PDF-Text gegenüberstellen, Beträge vergleichen, Rechnung wechseln, Hinweis beim Scan lesen und PDF separat öffnen | Beide Datenquellen eindeutig, kein Gleichheitsurteil, keine alte Vergleichsansicht. PDF-Text ohne Layout; externe Anzeige nur nach Bestätigung. | Offen |
| W20 | Mehrseitige Hybridrechnung, Offline-Modus, 125/150 % Anzeige | Vergleich ein-/ausblenden, Text scrollen, Druck auslösen, Original speichern und Hash vergleichen | Strukturansicht bleibt druckbar, Vergleich löst keine Netzverbindung aus, Originalbytefolge unverändert. Textgrenze wird angezeigt. | Offen |

Die Textansicht führt keine PDF-Skripte oder Links aus; kein PDF-Plugin eingebettet. Für Layout, Scan oder vollständige Sichtprüfung das PDF bewusst separat öffnen. PdfPig bleibt ein Parser außerhalb des Outlook-Prozesses.

## Ergänzung #24 – lokale formale Validierung

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W21 | Freigegebene lokale KoSIT-Pakete und Java; offizielle gültige UBL/CII und Ableitung ohne Käuferreferenz | Prüfen, Meldungen/Regel-ID vergleichen, Prüfbericht speichern, zwischen Rechnungen wechseln | Gültig/ungültig korrekt, Profil und Regel-ID sichtbar, neuer Beleg zunächst nicht geprüft, gespeichertes Original identisch | Offen |
| W22 | Mustang-CLI; offizielle oder synthetische Hybridfälle, danach Java entfernen | PDF prüfen, Container und XML getrennt lesen; fehlenden Validator und Offline-Modus prüfen | Kein pauschales Gültigkeitsurteil für technisch nicht prüfbare Fälle. Kein Upload/Netz nötig; Anzeige bleibt nutzbar | Offen |

## Ergänzung #27 – einzelner Setup-Freigabekandidat

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W23 | Saubere Windows-VM, je x86 und x64 Outlook Classic auf passendem Windows, Runtime vorhanden | Eine Setup-EXE anhand SHA-256 prüfen, doppelklicken, erkannten Build ansehen, Outlook starten | Deutsch, keine ZIP-/Bitness-Auswahl, richtige Benutzerregistrierung, Anzeige funktioniert, Mails unverändert | Offen |
| W24 | Nur neues Outlook / fehlende .NET- oder WebView2-Runtime / Outlook geöffnet / mehrdeutige Pfade | Jeweils Setup starten; Installation abbrechen oder wiederholen | Verständlicher Abbruch, keine neue COM-Registrierung, keine ungefragte Abhängigkeitsinstallation | Offen |
| W25 | Zwei geprüfte Installerstände | Erstinstallieren, aktualisieren, per Startmenü auf vorherigen Stand zurückgehen, erneut aktualisieren, über Windows deinstallieren | Richtige Version registriert, Rückfall und Entfernung funktionieren, Outlook und Originale unverändert; Windows-Apps-Eintrag passend | Offen |
| W26 | Office-Bitness nach Installation bewusst gewechselt | Neues Setup versuchen, über Windows entfernen, mit neuer Bitness neu installieren | Kein doppeltes Add-in; kontrollierter Wechsel und Kaltstart ohne Office-Schutzumgehung | Offen |

CI führt den Einzelinstallerbau und ZIP-/PE-/Hash-Kontrollen aus; ein grüner Lauf
ist weder Authenticode-Signierung noch eine Installation im echten Outlook.
