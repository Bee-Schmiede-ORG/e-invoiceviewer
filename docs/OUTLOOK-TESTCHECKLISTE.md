# Praktische Abnahme: E-Rechnungsviewer für Outlook Classic

**Manuelle Abnahme W01–W42: OFFEN / NICHT AUSGEFÜHRT.** Die automatisierten Windows-Nachweise unten sind getrennt und ersetzen keine Installation in Outlook Classic.

Kandidat 1.1.3: Einzelsetup und SHA-256 aus dem zugehörigen CI-Lauf verwenden. [Prüfkandidat 1.1.2](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48553936654/artifacts/16410291155) dient als Ausgangspunkt für Upgrade und Rückfall.

Vorheriges Prüfpaket: [Einzelsetup 1.1.0 mit SHA-256](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100924/artifacts/16402105861) (`viewer-1.1.0-setup.exe` mit eigener `.exe.sha256`, unsigniert). [Deutsche Installations- und Bedienungsanleitung](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/blob/feat/issue-27-single-setup/outlook/classic/WINDOWS-DE.md). Für den Einzelinstaller gelten W23–W26; der ZIP-Pfad in W01 bleibt nur ein Entwicklungs-/Notfalltest.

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

**Geprüfter Quellstand:** `55bcbd0c2afe54574497f6c81430921995efdcb1` in [#32](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/32). Ein späterer reiner Dokumentationscommit erzeugt keinen neuen Freigabekandidaten.

| Nachweis | Tatsächlich ausgeführt / Ergebnis | Keine Aussage über |
|---|---|---|
| [Root-CI](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100842) | 18 JavaScript-Regressionstests und XPI-Build grün | Outlook oder Installer |
| [Windows-CI 48537100924](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100924): portable Tests | 34 grün: 8 XML, 6 PDF, 6 Versions-/Filter, 7 simulierte HTTP, 7 Berichtsklassifizierung | Live-Release, echte Outlook-Nutzung |
| [Windows-CI 48537100924](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100924): native Tests | Je x86/x64 acht Architekturchecks, COM-/Lifecycle-, WinForms-Start- und sechs Handoff-Tests; 16 native Engine-Tests; WebView2-Testvorschau x86 und x64 tatsächlich gerendert | Registriertes Add-in, echter Outlook-Kaltstart, Druck und Office-Matrix |
| [Windows-CI 48537100924](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48537100924): Setup | Native Pakete x86/x64 gebaut, ZIP-/PE-Inhalt geprüft, Einzel-EXE gebaut und `sha256sum -c` grün; Probe ohne Outlook: Exit 2, keine Registrierung | Installations-, Upgrade-, Rückfall- oder Deinstallationsablauf am Zielgerät; keine Authenticode-Signatur |
| Lokaler Format-/Prüfvergleich (Nachweis in [#31](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/31) und [#32](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/32)) | Offizielle KoSIT-UBL/CII sowie ungültige UBL-Ableitung geprüft; zwei offizielle Mustang-Hybridprofile geprüft, unbekanntes Profil als technisch nicht prüfbar eingeordnet. Offizielle UBL/CII und zwei Hybridbelege angezeigt und bytegleich gespeichert; Hybrid-PDF-Text extrahiert. | Prüferfolg für jede beliebige Rechnung, jede CIUS-/Hybridversion oder reale Outlook-Dialoge |
| Abhängigkeiten und Parser | Lokaler NuGet-Abgleich mit transitiven Paketen ohne gemeldeten Befund in der abgefragten Quelle; PDF-Parsing außerhalb Outlooks | Kein unabhängiges Security- oder vollständiges Java-/PDF-Audit. W07/W13 offen: harte Obergrenze für jede interne PDF-Dekompression nicht nachgewiesen. |

## Ergänzung #22 – Originalrechnung speichern

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W14 | UBL/CII XML mit BOM/Zeilenenden, ZUGFeRD-/Factur-X-PDF, unterstütztes P7M, mehrere Rechnungen | Jeweils auswählen, „Original speichern“ betätigen und exportierte Bytes/Hashes mit dem Eingangsanhang vergleichen; WebView2-Fehler separat prüfen | Gewählte Originaldatei bytegleich, auch vollständiges Hybrid-PDF und CMS-Hülle; keine Neu-Serialisierung; keine Änderung von Mail oder Anhang | Offen |
| W15 | Schreibbarer und nicht schreibbarer Zielordner, vorhandene Zieldatei | Dialog abbrechen; danach speichern, denselben Namen erneut auswählen und Schreibfehler simulieren | Abbruch ohne Datei, Erfolgsmeldung nur nach Abschluss, bestehende Datei bleibt unverändert, verständliche Fehler, kein sichtbarer Teilbeleg | Offen |

#22: [eigene Windows-CI von PR #25](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48532531645) grün, einschließlich nativer Speicher-Regressionstests. W14/W15 bleiben manuell offen.

## Ergänzung #26 – Outlook-Kompatibilität und Sprache

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W16 | Windows 11, Microsoft 365 Classic / Outlook 2024, jeweils x86/x64 soweit verfügbar | Echte EXE/Office-Version und Bitness notieren; Standardinstallation, Click-to-Run, fehlender App-Paths-Eintrag, falsche Bitness, nur neues Outlook und unklare Installationen prüfen | Richtige Architektur; eindeutiger deutscher Abbruch bei nicht unterstützter/mehrdeutiger Installation; keine falsche COM-Registrierung | Offen |
| W17 | Ziel-Outlook mit Testprofil und üblichen weiteren Add-ins | Wiederholter Kaltstart/Shutdown, mehrere Explorer/Inspector-Fenster, Offline-/Exchange-Anhänge, Fehler im Viewer, Office-Update; Startzeit mit/ohne Add-in protokollieren | Keine Abstürze, unerwarteten Hänger oder erzwungene Reaktivierung; Viewerfehler beeinträchtigt Mailbetrieb nicht; sichere Entfernung/Rückfall möglich | Offen |
| W18 | Deutsche XML-/PDF-/EML- und Fehler-Fixtures, installierter Viewer | Menüs, Setup, Speichern, Fehler, Diagnosedialog, Update, Hilfe und ausgelieferte Nutzerdateien prüfen | Deutscher Standardpfad; keine italienischen Bedienmeldungen; Legacy-FatturaPA-Darstellung und Originalinhalte ausdrücklich getrennt | Offen |

Weitere ältere Outlook-Versionen nur als Best-effort mit tatsächlichem Nachweis aufführen. Synthetische PE-Tests ersetzen weder Registry-Integration auf realen Installationen noch echte Outlook-Starts. [Windows-CI #28](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48534106285) und [Windows-CI #29](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48535819755) grün; zwei gleich-bittige Installationen sind im Architektur-Test des Kandidaten enthalten. W16: den erkannten EXE-Build mit Datei → Office-Konto → Info zu Outlook abgleichen; die klassische Installationsvariante zusätzlich notieren.


## Ergänzung #23 – manueller PDF/XML-Vergleich

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W19 | Synthetische Hybridrechnungen mit gleichen und abweichenden Beträgen; ein PDF mit reinem Scan; ein mehrseitiges PDF; mehrere Rechnungen in derselben Mail | „Original-PDF gegenüberstellen“ öffnen, PDF-Seiten und Rechnungen mit den getrennten Pfeilaktionen wechseln; während eines Seitenwechsels eine andere Rechnung auswählen. PDF separat öffnen und Abbruch der Bestätigung prüfen. | Links Originallayout auch beim Scan, rechts strukturierte Daten; eindeutige Quellen und Seitenzahlen, nur die zur neuen Hybridrechnung gehörige erste Seite und keine automatische Gleichheitsbehauptung. Externe Anzeige nur nach Bestätigung. | Offen |
| W20 | Mehrseitige Hybridrechnung, Offline-Modus, 125/150 % Anzeige | Vergleich ein-/ausblenden, Text scrollen, Druck auslösen, Original speichern und Hash vergleichen | Strukturansicht bleibt druckbar, Vergleich löst keine Netzverbindung aus, Originalbytefolge unverändert. Textgrenze wird angezeigt. | Offen |

Die Bildvorschau reicht ausschließlich Seitenbilder an die Benutzeroberfläche weiter. Windows-PDF-Rasterung arbeitet pro Seite im ressourcenbegrenzten Kindprozess; kein PDF-Plugin oder aktiver PDF-Inhalt in WebView2. Die manuelle Windows-/Outlook-Abnahme prüft das Verhalten einschließlich Offline-Betrieb und Fehlschlägen.

## Ergänzung #24 – lokale formale Validierung

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W21 | Freigegebene lokale KoSIT-Pakete und Java; offizielle gültige UBL/CII und Ableitung ohne Käuferreferenz | Prüfen, Meldungen/Regel-ID vergleichen, Prüfbericht speichern, zwischen Rechnungen wechseln | Gültig/ungültig korrekt, Profil und Regel-ID sichtbar, neuer Beleg zunächst nicht geprüft, gespeichertes Original identisch | Offen |
| W22 | Synthetisches Hybrid-PDF mit und ohne installierte Java-Umgebung; freigegebener V1-Kandidat | „Rechnung prüfen“ klicken, dann Rechnung anzeigen, speichern und drucken | „Nicht geprüft“ für Hybrid, kein Mustang-Aufruf, Anzeige bleibt nutzbar | Offen |

## Ergänzung #27 – einzelner Setup-Freigabekandidat

| ID | Voraussetzungen | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|---|
| W23 | Saubere Windows-VM, je x86 und x64 Outlook Classic auf passendem Windows, Runtime vorhanden | Eine Setup-EXE anhand SHA-256 prüfen, doppelklicken, erkannten Build ansehen, Outlook starten | Deutsch, keine ZIP-/Bitness-Auswahl, richtige Benutzerregistrierung, Anzeige funktioniert, Mails unverändert | Offen |
| W24 | Nur neues Outlook / fehlende .NET- oder WebView2-Runtime / Outlook geöffnet / mehrdeutige Pfade | Jeweils Setup starten; Installation abbrechen oder wiederholen | Verständlicher Abbruch, keine neue COM-Registrierung, keine ungefragte Abhängigkeitsinstallation | Offen |
| W25 | Zwei geprüfte Installerstände | Erstinstallieren, aktualisieren, per Startmenü auf vorherigen Stand zurückgehen, erneut aktualisieren, über Windows deinstallieren | Richtige Version registriert, Rückfall und Entfernung funktionieren, Outlook und Originale unverändert; Windows-Apps-Eintrag passend | Offen |
| W26 | Office-Bitness nach Installation bewusst gewechselt | Neues Setup versuchen, über Windows entfernen, mit neuer Bitness neu installieren | Kein doppeltes Add-in; kontrollierter Wechsel und Kaltstart ohne Office-Schutzumgehung | Offen |

CI führt den Einzelinstallerbau und ZIP-/PE-/Hash-Kontrollen aus; ein grüner Lauf
ist weder Authenticode-Signierung noch eine Installation im echten Outlook.

## Freigabeblocker #34 – Netzverkehr und Microsoft Defender

Nur auf einer isolierten Windows-VM mit Outlook Classic und einem leeren Testprofil
prüfen. Kein produktives Postfach, keine echten Rechnungen, keine Netzfreigaben
oder Netzwerkdrucker mit Echtdaten. Defender, Firewall, SmartScreen und
Office-Schutz nicht ausschalten. Für jeden Lauf Commit, CI-Artefakt, SHA-256,
Windows-/Outlook-Build, Bitness und WebView2-Version notieren.

| ID | Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|
| W27 | Synthetisches mehrseitiges Hybrid-PDF und Hybrid-Scan öffnen. Original-PDF neben XML anzeigen, blättern und den Beleg wechseln. | Scan visuell lesbar, beide Quellen beschriftet, kein automatisches Gleichheitsurteil, keine alte PDF-Seite nach Belegwechsel. | Nicht geprüft |
| W28 | Synthetischen XML-Beleg mit regelgerechtem und fehlerhaftem Beispiel prüfen. Dann lokales Prüfwerkzeug fehlen lassen. Bericht lesen, TXT speichern und PDF lokal über „Microsoft Print to PDF“ ausgeben. | Gültig, ungültig und technisch nicht prüfbar eindeutig; Export enthält Befund statt Freigabeversprechen; PDF zeigt alle Seiten und wird nicht automatisch gesendet. | Nicht geprüft |
| W29 | Kontrolliert einen harmlosen Testworker an Timeout/Arbeitsgrenze bringen. Danach in Outlook Standardbeleg, Scan und normales PDF öffnen. | Verarbeitung endet, Outlook bleibt bedienbar, deutsche Meldung und keine temporären Reste; Standardfälle funktionieren weiter. | Nicht geprüft |
| W30 | Phasen unten mit Prozess- und Netzwerkaufzeichnung durchführen. | Verbindungen ihren Prozessen und Auslösern zugeordnet. Unerwartete Ziele oder nicht einordenbare Verbindungen bleiben offen. | [WebView2-Teil geprüft](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48570992048/job/149238654733); Outlook-/Validator-Gesamtpfad für 1.2.0 nicht vollständig belegt |
| W31 | CI-Setup und natives ZIP anhand SHA-256 verifizieren. Setup und entpackte Komponenten auf dem Ziel-Windows mit aktiver Echtzeitüberwachung per Defender scannen. | Scanabschluss pro Verzeichnis und keine Erkennung belegt. Schutzkonfiguration unverändert. | [Windows-CI mit aktiver Echtzeitüberwachung ohne Fund](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48571260412/job/149239601733); Ziel-Windows nicht belegt |

**Netzprüfung (W30):** Prozessstarts, TCP/UDP und DNS erfassen, z. B. mit
[Microsoft Sysmon](https://learn.microsoft.com/de-de/sysinternals/downloads/sysmon)
mit bereits für die Test-VM eingerichtetem Ereignisprotokoll (Ereignisse 1, 3,
22). Nur bei Bedarf [Windows Pktmon](https://learn.microsoft.com/de-de/windows-server/administration/windows-commands/pktmon)
für kurze Metadatenaufzeichnungen ergänzen. In jeder Phase Beginn und Ende in
UTC markieren. Prozessbaum und Zeitstempel gemeinsam betrachten; Outlook,
Viewer, PDF-Worker, WebView2, optional Java sowie bewusst gestartete Browser und
PDF-Programme getrennt auswerten. Erst den Windows-Leerlauf und Outlook ohne
Viewer als Vergleich messen, dann:

1. Viewer mit synthetischem Hybrid-PDF und XRechnung starten, anzeigen,
   blättern, lokal in eine Testdatei drucken und bytegetreu speichern.
2. Dieselben Anzeigefunktionen offline wiederholen. Optionale lokale KoSIT-Abnahme
   separat erfassen, falls die freigegebene Prüfwerkzeug-Version eingerichtet ist.
3. Bewusst die Updateprüfung anklicken. Den Metadatenabruf und eine ggf.
   bestätigte Browsernavigation auseinanderhalten. Externes PDF-Öffnen separat
   nach Bestätigung mit einem synthetischen Testdokument erfassen.

Für Verbindungen Zielname/IP/Port, Protokoll, Prozess und Auslöser festhalten.
Eine Microsoft-IP ist kein Beweis für Diagnosedaten oder für eine
Rechnungsübertragung. Eine verschlüsselte Verbindung ohne Inhaltseinblick als
solche dokumentieren. Keine Rohprotokolle aus produktiven Profilen veröffentlichen.

**Defender (W31):** `outlook/classic/scripts/scan_candidate.ps1` prüft die
SHA-256-Dateien und scannt Setup, entpacktes Setup und natives Paket. 7-Zip
muss als vertrauenswürdiges Testwerkzeug vorhanden sein. Kandidat wird dabei
nicht ausgeführt. Scanabschluss, Engine-/Signaturversion und Status des
Echtzeitschutzes festhalten. Hosted Windows-CI mit vorgefundenem deaktivierten
Echtzeitschutz ersetzt W31 nicht. Aus dem Scan folgt keine Aussage über beliebige
künftige Mailanhänge.

## Status an der Outlook-Mail und Prüfvermerk

| ID | Voraussetzungen und Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|
| W32 | Synthetische E-Mails mit 0, 1 und mehreren Anhängen, gültigem und ungültigem XML sowie deaktivierter/nicht eingerichteter Validierung; Auswahl in Haupt- und Nachrichtenfenster wechseln | Gültig erst nach Regelergebnis für die konkrete Rechnung; „nicht geprüft“ und „technisch nicht prüfbar“ unterscheiden; kein Ergebnis einer anderen Mail übernehmen. | Nicht geprüft |
| W33 | In einer einfachen Testmail einen Prüfvermerk zuerst abbrechen und dann bestätigen; erneut versuchen, Mail danach ändern und zwischen Mails wechseln. Mit HTML-, RTF-, geschützter und S/MIME-Mail sowie schreibgeschütztem Speicher wiederholen. | Keine automatische Mailänderung oder Versand; nach Bestätigung höchstens ein Vermerk in einem unterstützten Mailtyp, ursprünglicher Text und Anhänge unverändert; nicht unterstützte oder inzwischen geänderte Mail nicht umschreiben, nur Kopieren anbieten. | Nicht geprüft |
| W34 | Zwischen mehreren Rechnungen wechseln, darunter zwei PDFs mit mehreren Seiten; ein Scan und eine XRechnung ohne PDF | Rechnungs- und Seitennavigation sind unterscheidbar. Beim Wechsel kein Bild/Prüfstatus des vorherigen Belegs; XRechnung bleibt als formatierte Übersicht lesbar. | Nicht geprüft |


## Lokale Regelwerke und Befund-CSV (1.1.2)

| ID | Durchführung in echtem Outlook Classic, nur synthetisch | Erwartetes Ergebnis | Status |
|---|---|---|---|
| W35 | Mit freigegebenem KoSIT aus einem Offline-Testprofil gültiges UBL/CII und referenzierten negativen Fall prüfen. Dann einen Regelbestand mit einer veränderten Datei versuchen. | Gültig/ungültig nach Originalregeln; verändertes oder fehlendes Paket technisch nicht prüfbar. Bei Warnungsbefund Schweregrad nicht eigenmächtig erhöhen. | Nicht geprüft |
| W36 | Prüfbericht mit mehreren Befunden als CSV speichern; Datei in Tabellenprogramm öffnen und auf Inhalt, Spalten, Originaltext, Umlaute und Dateikollision prüfen. Danach TXT und PDF ausgeben. | Status, gekennzeichnete Versionen und echte Befunde, keine Formelberechnung, keine Überschreibung, kein automatisches Senden. | Nicht geprüft |
| W37 | Von 1.1.1 auf 1.1.2 wechseln, installierte Regelwerkhashes dokumentieren, vorhandenen App-Rückfall ausführen und lokalen verifizierten Regelsatz wiederherstellen. | Richtiger Viewer und Regelstand, gleiche Testrechnung wird nach dem nachgewiesenen Regelstand geprüft; Outlook und Originale bleiben unverändert. | Nicht geprüft |

## Eigener Outlook-Reiter „E-Rechnungen“

| ID | Voraussetzung und Durchführung | Erwartetes Ergebnis | Status |
|---|---|---|---|
| W38 | Outlook Classic-Hauptfenster und separat geöffnete Testmail bei 100 und 150 % Skalierung. Reiter öffnen, Fenster auch schmal machen. | Eigener Reiter bleibt auffindbar, zwei große beschriftete Symbole. Anzeige/Prüfung, Status/Vermerk und Hilfe sind getrennt. Beim Verfassen kein zusätzlicher Reiter. | Nicht geprüft |
| W39 | Ein eindeutiger synthetischer XRechnung-Anhang, dann eine Mail mit mehreren Anhängen, darunter mehr als eine Rechnung. Jeweils „Rechnung anzeigen“ und „Rechnung prüfen“ vergleichen. | Anzeigen startet keine Validierung. Prüfen validiert bei eindeutigem Einzelanhang lokal nach ausdrücklichem Klick. Für mehrere Kandidaten kein voreiliges Prüfergebnis; gewählten Beleg erst im Viewer prüfen. | Nicht geprüft |
| W40 | Ohne Netzwerk „Kurzanleitung“ und „Info“ öffnen, danach Testmail wechseln und vorhandenen Prüfvermerk-Befehl testen. | Kurzanleitung und Version lokal verfügbar. Nebenwirkungen und bisherige Statusgrenzen bleiben unverändert. | Nicht geprüft |


## Freigabeschranke: keine Verarbeitung ohne Klick

| ID | Durchführung in echtem Outlook Classic, nur synthetisch | Erwartetes Ergebnis | Status |
|---|---|---|---|
| W41 | Synthetische Mail mit Anhang zustellen, auswählen und im separaten Fenster öffnen; zwischen bereits geprüfter und ungeprüfter Mail wechseln. Viewer- und Validatorprozesse sowie unveränderte Mail/Anhänge beobachten. Erst anschließend die jeweiligen Befehle anklicken. | Eingang, Öffnen und Auswahl starten keinen Viewer, speichern keinen Anhang, prüfen nichts und ändern keine Mail. Im Menüband erscheint ausschließlich ein bereits ermitteltes passendes Ergebnis oder „nicht geprüft“. Erst bewusste Klicks lösen ihre jeweilige Aktion aus. | Nicht geprüft |
| W42 | Eine gültige synthetische XRechnung prüfen und Bericht im Dialog, TXT, PDF-Ausgabe und CSV lesen. | Jede Ausgabe sagt deutlich: Eine erfolgreiche E-Rechnungsvalidierung ersetzt keine Prüfung auf Schadsoftware (Virenscan). | Nicht geprüft |
