# Optionale Offline-Prüfung

Die Anzeige benötigt weder Java noch Validatoren. „Rechnung prüfen“ führt
die Regelprüfung ausdrücklich auf Anforderung aus, in einem separaten
Java-Prozess aus dem Viewer, nie aus Outlook. Die Originalrechnung bleibt
unverändert. Kein Upload und kein lokaler Server.

Für die Prüfung JDK/JRE 17 oder 21 aus vertrauenswürdiger Quelle installieren
und JAVA_HOME setzen (Java muss unter bin/java.exe liegen). Unter
%LOCALAPPDATA%\BeeSchmiede\EInvoiceViewer\Validation ablegen:

- [KoSIT Validator 1.6.3](https://github.com/itplr-kosit/validator/releases/tag/v1.6.3):
  validator-1.6.3-standalone.jar. Komplette
  [XRechnung-Konfiguration 2026-08-31](https://github.com/itplr-kosit/validator-configuration-xrechnung/releases/tag/v2026-08-31)
  unverändert in den Unterordner XRechnung entpacken (scenarios.xml direkt
  darin; SHA-256 des ZIP: 2530cd107c414511c5d0462ec10f886910395abfca820db82e83d70bf01221a8).
ZUGFeRD-/Factur‑X-PDFs werden angezeigt, aber in Version 1 **nicht validiert**.
Mustang ist deaktiviert und soll dafür nicht installiert werden (siehe #34).

Validatoren und Java werden nicht mitgeliefert oder automatisch installiert.
Nur Originalpakete verwenden. Der Viewer prüft den SHA‑256-Wert des KoSIT-JARs
  und alle 97 Dateien der entpackten Konfiguration gegen die fest hinterlegte
  Originalfassung. Fehlende, geänderte oder zusätzliche Einträge sowie symbolische
  Links und Windows-Verzeichnisverknüpfungen werden abgelehnt. Nur die geprüften
  Bytes werden in einen lokalen Arbeitsordner kopiert und von Java verwendet;
  es wird nichts automatisch heruntergeladen. Die lokale Java-Installation muss
  weiterhin aus vertrauenswürdiger Quelle stammen. KoSIT ist Apache-2.0; Saxon-HE ist MPL-2.0, in KoSIT bereits integriert.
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
