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
- Für Hybrid-PDF optional
  [Mustang-CLI 2.26.0](https://github.com/ZUGFeRD/mustangproject/releases/tag/core-2.26.0):
  Mustang-CLI-2.26.0.jar. Bei Rechnungen im PDF werden Container- und XML-Bericht getrennt ausgewiesen.

Validatoren und Java werden nicht mitgeliefert oder automatisch installiert.
Nur Originalpakete verwenden. Der Viewer prüft die JAR- und Szenario-Hashes
für die unterstützte Version; die vollständigen Regeln aus dem überprüften ZIP
sind als vertrauenswürdiger lokaler Werkzeugsatz zu installieren. KoSIT und
Mustang sind Apache-2.0; Saxon-HE ist MPL-2.0, in KoSIT bereits integriert.
Kein separater Saxon-/IKVM-Stack und keine proprietäre Komponente werden
übernommen. Die Versionspins müssen bei neuen fachlichen Anforderungen und
Sicherheitsmeldungen kontrolliert aktualisiert werden.

Das Ergebnis unterscheidet „nicht geprüft“, gültig/ungültig nach
angegebenem Profil und „technisch nicht prüfbar“. Fehlende Werkzeuge,
falsches XML-Profil oder Timeout sind kein gültiger Bericht. Regelhinweise
stammen unverändert vom Validator, teilweise in englischer Sprache.
Als Klartext lokal speicherbar, kein Zahlungs- oder Signatururteil.
