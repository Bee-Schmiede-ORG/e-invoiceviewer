# Optionale Offline-Prüfung

Die Anzeige benötigt weder Java noch Validatoren. „Rechnung prüfen“ führt
die Regelprüfung ausdrücklich auf Anforderung aus, in einem separaten
Java-Prozess aus dem Viewer, nie aus Outlook. Die Originalrechnung bleibt
unverändert. Kein Upload und kein lokaler Server.

Für die Prüfung liefert der Offline-Installer eine private Java-21-Laufzeit
(per `jlink`, ohne Änderungen an `JAVA_HOME` oder `PATH`) sowie alle
Prüfwerkzeuge direkt unter `%LOCALAPPDATA%\BeeSchmiede\EInvoiceViewer\Validation` mit:

- [KoSIT Validator 1.6.3](https://github.com/itplr-kosit/validator/releases/tag/v1.6.3):
  validator-1.6.3-standalone.jar. Komplette
  [XRechnung-Konfiguration 2026-08-31](https://github.com/itplr-kosit/validator-configuration-xrechnung/releases/tag/v2026-08-31)
  unverändert in den Unterordner XRechnung entpacken (scenarios.xml direkt
  darin; SHA-256 des ZIP: 2530cd107c414511c5d0462ec10f886910395abfca820db82e83d70bf01221a8).
## ZUGFeRD / Factur-X (manuelle Prüfung)

Unterstützte Prüfprofile von ZUGFeRD 2.5.2 / Factur-X 1.09.2: MINIMUM,
BASIC WL, BASIC, EN16931 und EXTENDED. Befund „gültig“ setzt ein passendes
Profil, genau die zugeordnete XML, PDF/A und bestandene XSD-/Schematronregeln
voraus. In MINIMUM und BASIC WL gilt nur das eingeschränkte Profil, kein
EN-16931-Vollprofil. Nicht unterstützte Beziehungen oder widersprüchliche
Metadaten erhalten kein grünes Gesamturteil. Der Viewer prüft keine visuelle
Gleichheit von PDF-Inhalt und XML. Mustang 2.26.0 bleibt deaktiviert.

Lokale Voraussetzungen (nur für die Prüfung, nicht für die Anzeige):

- Ein lokal installiertes JDK 21, mit `JAVA_HOME` auf dessen Hauptordner
  (der Hybrid-XML-Helfer verwendet den Java-Quelltextstart). Für den Validator
  eine gepflegte, vertrauenswürdige Windows-Distribution verwenden.
- Das unveränderte offizielle FeRD-ZIP `ZUGFeRD_2.5.2_DE.zip` mit SHA-256
  `4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e`
  unter `Validation/Factur-X` ablegen.
- Den zur vorhandenen KoSIT-Prüfung verwendeten `validator-1.6.3-standalone.jar`
  im Verzeichnis `Validation` ablegen. Das XRechnung-Regelpaket ist für
  eigenständige XRechnungen, nicht für das ZUGFeRD-XML erforderlich.
- `cli-1.30.4.jar` aus `installed/bin` des offiziellen signierten
  veraPDF-Greenfield-Installationspakets unter `Validation` ablegen.
  Die EXE/JAR-Prüffassung lautet SHA-256
  `61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac`.
  Der ähnlich benannte Maven-Download hat eine andere Prüfsumme und wird
  nicht akzeptiert. Quellen und Signaturprüfung:
  [VALIDIERUNG-HYBRID-NACHWEIS](../../docs/VALIDIERUNG-HYBRID-NACHWEIS.md).

Basis für `Validation` ist `%LOCALAPPDATA%/BeeSchmiede/EInvoiceViewer`.
Der Viewer lädt keine Prüfpakete herunter. Fehlende, nicht verifizierte oder
unvollständige Bestandteile führen zu „Technisch nicht prüfbar“. Für
abweichende Profile, insbesondere einen eigenständigen eingebetteten
XRechnung-Referenzfall, erfolgt in diesem Prüfkandidaten kein stiller
Wechsel auf ein anderes Regelwerk. Keine Prüfung beim E-Mail-Empfang.

Die Windows-Jobgrenzen begrenzen Zeit, Speicher und Kindprozesse, ersetzen
aber keine Betriebssystem-Netzsandbox. Die praktische Sicherheitsabnahme
dieses neuen Validatorpfads auf Ziel-Windows bleibt Freigabevoraussetzung.

Validatoren und die private Java-21-Laufzeit werden vollständig offline mitgeliefert.
Nur geprüfte Originalpakete werden verwendet. Der Viewer prüft den SHA‑256-Wert des KoSIT-JARs
  und alle 97 Dateien der entpackten Konfiguration gegen die fest hinterlegte
  Originalfassung. Fehlende, geänderte oder zusätzliche Einträge sowie symbolische
  Links und Windows-Verzeichnisverknüpfungen werden abgelehnt. Nur die geprüften
  Bytes werden in einen lokalen Arbeitsordner kopiert und von Java verwendet;
  es wird nichts automatisch heruntergeladen. KoSIT ist Apache-2.0; Saxon-HE ist MPL-2.0, in KoSIT bereits integriert; veraPDF wird unter MPL-2.0 verwendet.
Kein separater Saxon-/IKVM-Stack und keine proprietäre Komponente werden
übernommen. Die Versionspins müssen bei neuen fachlichen Anforderungen und
Sicherheitsmeldungen kontrolliert aktualisiert werden.

Das Ergebnis unterscheidet „nicht geprüft“, gültig/ungültig nach
angegebenem Profil und „technisch nicht prüfbar“. Fehlende Werkzeuge,
falsches XML-Profil oder Timeout sind kein gültiger Bericht. Regelhinweise
stammen unverändert vom Validator, teilweise in englischer Sprache.
Als Klartext lokal speicherbar, kein Zahlungs- oder Signatururteil.

## Bericht weiterverwenden

„Befunde als CSV …“ speichert lokal eine UTF-8-Datei mit Semikolon,
Gesamtstatus, Prüfwerkzeug/Profil und den tatsächlich ausgegebenen Befunden
(Regel-ID, Schweregrad, XML-Position soweit gemeldet, Originalmeldung).
Verständliche Ergänzungen werden nur für eindeutig zugeordnete Regeln
angezeigt, z. B. [BR-CO-16](https://docs.peppol.eu/poacc/billing/3.0/rules/ubl-tc434/BR-CO-16/)
(Zahlbetrag) und [BR-CO-17](https://docs.peppol.eu/poacc/billing/3.0/rules/ubl-tc434/BR-CO-17/)
(Umsatzsteuerbetrag). Nicht übersetzte Regeln behalten den Originaltext;
die Ergänzungen ändern das Ergebnis der offiziellen Prüfung nicht.
Fehlende Validatoren erzeugen keine fingierten Einzelbefunde. Inhalte,
die Tabellenprogramme als Formeln interpretieren könnten, werden beim
Export als Klartext behandelt. Der CSV-Export ist kein Regelwerkskatalog
und kann Rechnungsdaten enthalten: Nur bewusst weitergeben.

Keine Datei wird automatisch gespeichert, hochgeladen oder versendet.
TXT und die lokale PDF-Ausgabe bleiben wie bisher verfügbar.

Beispiel aus der synthetischen KoSIT-Abnahme: Eine fehlerhafte IBAN-Prüfsumme
meldet das gepinnte XRechnung-Profil unter BR-DE-19 als **Warnung**. Das
Rechenergebnis der IBAN bestätigt weder das Konto noch den Kontoinhaber.
Der Viewer wertet eine amtliche Warnung nicht eigenständig als Ablehnung.
